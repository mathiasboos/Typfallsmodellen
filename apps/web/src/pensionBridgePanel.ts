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
  ALL_PARTS,
  BOUNDS,
  LAST_AGE,
  LIFELONG,
  OCC_FOLLOWS_CLAIM,
  OCC_PAYOUTS,
  PART_KEYS,
  SEX,
  bridgeRunsKey,
  compare,
  defaultBridgeInput,
  earliestClaim,
  normaliseBridge,
  occPayoutName,
  partName,
  riktalderOf,
  runClaims,
} from "./pensionBridge.js";
import type {
  Bridge,
  BridgeChoice,
  BridgeInput,
  BridgeSource,
  BridgeYear,
  ClaimRun,
  OccSource,
  PartKey,
  SexId,
} from "./pensionBridge.js";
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
  /** The last runs, kept while only the budget, the lifespan or the comparison move. */
  let cached: { key: string; runs: { early: ClaimRun; late: ClaimRun; modelExpectedLifespan: number } } | undefined;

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

  /** A row of buttons under a caption, as the other tabs' pickers read. */
  function pick(box: HTMLElement, caption: (l: Lang) => string): HTMLElement {
    const wrap = h("div", "pa-pick");
    const label = h("span", "pa-pick-label");
    const apply = (l: Lang) => {
      label.textContent = caption(l);
    };
    apply(lang);
    relabels.push(apply);
    wrap.append(label, box);
    return wrap;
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

  /**
   * Where the allmän pension's amounts come from.
   *
   * The tab's whole claim is that the model answers the question, so the model
   * is what it opens on. But a person who has a real forecast in hand -- from
   * minPension, or an orange envelope -- is better served by their own numbers
   * than by a typfall that is only near them, and the comparison itself (the
   * bridge, the tax, the break-even) is the same either way. Typing one in
   * says only what the allmän pension pays; everything else stays the model's.
   */
  const sourceBox = h("div", "panel-toggle pa-toggle");
  sourceBox.dataset.action = "bridge-source";
  const SOURCE_TEXT: readonly { key: BridgeSource; text: (l: Lang) => string }[] = [
    { key: "model", text: (l) => say(l, "Från Typfallsmodellen", "Use Typfallsmodellen") },
    { key: "own", text: (l) => say(l, "Mata in själv", "Enter them") },
  ];
  const sourceButtons = SOURCE_TEXT.map((choice) => {
    const button = h("button", "panel-btn");
    button.type = "button";
    button.dataset.source = choice.key;
    button.addEventListener("click", () => pickSource(choice.key));
    sourceBox.append(button);
    return { ...choice, button };
  });
  const nameSources = (l: Lang) => {
    for (const one of sourceButtons) one.button.textContent = one.text(l);
  };
  relabels.push(nameSources);
  nameSources(lang);
  grid.append(pick(sourceBox, (l) => say(l, "Allmänna pensionens belopp", "The public pension's amounts")));

  /**
   * Switching to own amounts starts from the model's own, rather than nought.
   *
   * Two empty boxes would make every figure on the page read zero until both
   * are filled, and the first thing anybody does with their own forecast is
   * compare it with the model's -- which needs the model's to still be there.
   */
  function pickSource(source: BridgeSource): void {
    if (source === "own" && input.source === "model" && bridge) {
      set({
        source,
        ownEarly: Math.round(bridge.early.firstPublicMonthly),
        ownLate: Math.round(bridge.late.firstPublicMonthly),
      });
      return;
    }
    set({ source });
  }

  const choices = h("div", "bridge-choices");
  choices.dataset.role = "bridge-choices";
  grid.append(choices);

  /** One choice's card: its claim age, and what the allmän pension pays a month. */
  function choiceCard(
    key: "a" | "b",
    colour: string,
    title: (l: Lang) => string,
    tag: (l: Lang) => string,
    age: { value: number; apply: (v: number) => void; setting: string },
    own: { value: number; apply: (v: number) => void; setting: string },
  ) {
    const card = h("div", "bridge-choice");
    card.dataset.choice = key;
    card.style.borderTopColor = `var(${colour})`;
    const head = h("p", "kpi-label");
    const name = document.createElement("span");
    const kind = h("span", "bridge-choice-tag");
    head.append(name, kind);
    card.append(head);
    choices.append(card);

    const inner = fieldSet(card, relabels, lang);
    const ageField = inner.number(age.value, BOUNDS.claimAge, age.apply);
    ageField.element.dataset.setting = age.setting;
    const ageLabel = inner.field(ageField.element, (l) => ({ label: say(l, "Tar ut vid ålder", "Claim at age") }));

    const ownField = inner.number(own.value, BOUNDS.ownMonthly, own.apply);
    ownField.element.dataset.setting = own.setting;
    inner.field(ownField.element, (l) => ({
      label: say(l, "Allmän pension per månad, före skatt", "Public pension per month, before tax"),
      hint: say(l, "första hela året", "the first whole year"),
    }));

    relabels.push((l) => {
      name.textContent = title(l);
      kind.textContent = tag(l);
    });
    name.textContent = title(lang);
    kind.textContent = tag(lang);
    return { ageField, ownField, ageLabel };
  }

  const cardA = choiceCard(
    "a",
    EARLY_COLOUR,
    (l) => say(l, "Val A", "Choice A"),
    (l) => say(l, "ta ut tidigt", "claim early"),
    { value: input.earlyAge, apply: (earlyAge) => set({ earlyAge }), setting: "bridgeEarly" },
    { value: input.ownEarly, apply: (ownEarly) => set({ ownEarly }), setting: "bridgeOwnEarly" },
  );
  const cardB = choiceCard(
    "b",
    LATE_COLOUR,
    (l) => say(l, "Val B", "Choice B"),
    (l) => say(l, "vänta", "wait"),
    { value: input.lateAge, apply: (lateAge) => set({ lateAge }), setting: "bridgeLate" },
    { value: input.ownLate, apply: (ownLate) => set({ ownLate }), setting: "bridgeOwnLate" },
  );
  const earlyField = cardA.ageField;
  const lateField = cardB.ageField;
  const earlyLabel = cardA.ageLabel;
  const lateLabel = cardB.ageLabel;

  /** What waiting buys a month, under the two cards it is the difference between. */
  const gainNote = h("p", "pa-note bridge-gain");
  gainNote.dataset.role = "bridge-gain";
  grid.append(gainNote);

  /**
   * Which parts of the allmän pension the comparison counts.
   *
   * Rebuilt on every render because the amounts beside each box are read off
   * the run, and the boxes themselves are only four.
   */
  const partsBox = h("div", "bridge-parts");
  partsBox.dataset.role = "bridge-parts";
  grid.append(partsBox);

  function drawParts(b: Bridge | undefined, l: Lang): void {
    partsBox.replaceChildren();
    partsBox.hidden = input.source === "own";
    if (partsBox.hidden) return;
    const heads = [
      headCell(say(l, "I jämförelsen", "In the comparison")),
      headCell(b ? say(l, `A, ${b.early.claimAge} år`, `A, age ${b.early.claimAge}`) : "A"),
      headCell(b ? say(l, `B, ${b.late.claimAge} år`, `B, age ${b.late.claimAge}`) : "B"),
    ];
    const rows = PART_KEYS.map((key) => {
      const box = document.createElement("input");
      box.type = "checkbox";
      box.checked = input.parts[key];
      box.dataset.part = key;
      box.addEventListener("change", () => set({ parts: { ...input.parts, [key]: box.checked } }));
      const label = document.createElement("label");
      label.className = "bridge-part";
      const text = document.createElement("span");
      text.textContent = partName(key, l);
      label.append(box, text);
      const first = document.createElement("td");
      first.append(label);
      return row([
        first,
        cell(b ? kronor(Math.round(b.early.firstParts[key]), l) : "–", "num"),
        cell(b ? kronor(Math.round(b.late.firstParts[key]), l) : "–", "num"),
      ]);
    });
    partsBox.append(tableOf("bridge-parts-table", "bridge-parts-table", heads, rows));
    partsBox.append(
      h(
        "p",
        "pa-note",
        say(
          l,
          `Kronor per månad före skatt, första hela året, ur Typfallsmodellen. Pensionsrätter tjänas in till den ålder du slutar arbeta. Garantipension och inkomstpensionstillägg betalas tidigast från riktåldern (${riktalderOf(input.born)} år) och prövas mot inkomstpensionen.`,
          `Kronor per month before tax, the first whole year, from Typfallsmodellen. Pension rights are earned until the age you stop working. The guarantee pension and the income pension supplement are paid from the target retirement age (${riktalderOf(input.born)}) at the earliest and are tested against the income pension.`,
        ),
      ),
    );
  }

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

  /**
   * The occupational pension's amount, the model's or one's own.
   *
   * Its own switch rather than the allmän pension's: a person who has their
   * annual statement from Alecta knows what that pension pays but not what
   * their inkomstpension will be, and the other way round. The age it starts
   * and the period it is paid over stay the settings above -- what is typed
   * here is the amount per month inside that window.
   */
  const occSourceBox = h("div", "panel-toggle pa-toggle");
  occSourceBox.dataset.action = "bridge-occ-source";
  const OCC_SOURCE_TEXT: readonly { key: OccSource; text: (l: Lang) => string }[] = [
    { key: "model", text: (l) => say(l, "Från Typfallsmodellen", "Use Typfallsmodellen") },
    { key: "capital", text: (l) => say(l, "Eget kapital", "Your own capital") },
    { key: "own", text: (l) => say(l, "Mata in själv", "Enter them") },
  ];
  const occSourceButtons = OCC_SOURCE_TEXT.map((choice) => {
    const button = h("button", "panel-btn");
    button.type = "button";
    button.dataset.source = choice.key;
    button.addEventListener("click", () => pickOccSource(choice.key));
    occSourceBox.append(button);
    return { ...choice, button };
  });
  const nameOccSources = (l: Lang) => {
    for (const one of occSourceButtons) one.button.textContent = one.text(l);
  };
  relabels.push(nameOccSources);
  nameOccSources(lang);
  grid.append(pick(occSourceBox, (l) => say(l, "Tjänstepensionens belopp", "The occupational pension's amount")));

  function pickOccSource(occSource: OccSource): void {
    // Each way starts from what the model worked out, so switching shows the
    // same pension until a figure is changed.
    if (bridge && input.occSource !== occSource) {
      if (occSource === "own") {
        set({ occSource, ownOcc: Math.round(bridge.late.firstOccMonthly) });
        return;
      }
      if (occSource === "capital") {
        set({ occSource, occCapital: Math.round(bridge.modelOccCapital) });
        return;
      }
    }
    set({ occSource });
  }

  const occCapitalField = number(input.occCapital, BOUNDS.occCapital, (occCapital) => set({ occCapital }));
  occCapitalField.element.dataset.setting = "bridgeOccCapital";
  const occCapitalLabel = field(occCapitalField.element, (l) => ({
    label: say(l, "Tjänstepensionskapital när du slutar arbeta", "Occupational capital when you stop working"),
    hint: occCapitalHint(l),
  }));

  /** What the capital box is: the model's own, or the one being compared with it. */
  function occCapitalHint(l: Lang): string {
    if (input.occSource !== "capital") return say(l, "modellens eget", "the model's own");
    const model = bridge === undefined ? undefined : Math.round(bridge.modelOccCapital);
    return model === undefined
      ? say(l, "i referensårets priser", "in the reference year's prices")
      : say(
          l,
          `modellens eget är ${kronor(model, l)} kr; pensionen räknas om i proportion`,
          `the model's own is ${kronor(model, l)} SEK; the pension is scaled in proportion`,
        );
  }

  const ownOccField = number(input.ownOcc, BOUNDS.ownMonthly, (ownOcc) => set({ ownOcc }));
  ownOccField.element.dataset.setting = "bridgeOwnOcc";
  const ownOccLabel = field(ownOccField.element, (l) => ({
    label: say(l, "Tjänstepension per månad, före skatt", "Occupational pension per month, before tax"),
    hint: ownOccHint(l),
  }));

  /** What the figure in the box is: the model's first whole year, or your own. */
  function ownOccHint(l: Lang): string {
    if (input.occSource === "own") return say(l, "under utbetalningstiden ovan", "over the payout period above");
    if (input.occSource === "capital") {
      return say(l, "ur kapitalet du angett, första hela året", "from the capital you gave, the first whole year");
    }
    return say(l, "modellens egen, första hela året", "the model's own, the first whole year");
  }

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
  /**
   * The ages worth planning to, as buttons.
   *
   * The answer moves more with this number than with anything else on the
   * form, so it should be a thing you push rather than a thing you type: the
   * four ages are the ones people actually ask about, and "modellens egen" is
   * the model's own expected lifespan for this cohort, which the field reads
   * as 0.
   */
  const LIFESPAN_PRESETS: readonly number[] = [0, 85, 90, 95, 100];
  const lifespanBox = h("div", "panel-toggle pa-toggle");
  lifespanBox.dataset.action = "bridge-lifespan";
  lifespanBox.setAttribute("role", "group");
  const lifespanButtons = LIFESPAN_PRESETS.map((age) => {
    const button = h("button", "panel-btn");
    button.type = "button";
    button.dataset.lifespan = String(age);
    button.addEventListener("click", () => set({ lifespan: age }));
    lifespanBox.append(button);
    return { age, button };
  });
  const nameLifespans = (l: Lang) => {
    for (const one of lifespanButtons) {
      one.button.textContent =
        one.age === 0 ? say(l, "Modellens egen", "The model's own") : say(l, `${one.age} år`, String(one.age));
    }
  };
  relabels.push(nameLifespans);
  nameLifespans(lang);
  grid.append(pick(lifespanBox, (l) => say(l, "Planerar till", "Plan to")));

  const lifespanField = number(input.lifespan, { min: 0, max: BOUNDS.lifespan.max, step: 1 }, (lifespan) =>
    set({ lifespan }),
  );
  lifespanField.element.dataset.setting = "bridgeLifespan";
  const lifespanLabel = field(lifespanField.element, (l) => ({
    label: say(l, "Planerar till ålder", "Plan to age"),
    hint: lifespanHint(l),
  }));

  /** The chance of living to the age being planned to, read from the age work stops. */
  function lifespanHint(l: Lang): string {
    if (!bridge) return say(l, "0 = modellens egen", "0 = the model's own");
    const chance = share(bridge.survival(bridge.lifespan), l);
    return say(
      l,
      `Chans att leva till ${bridge.lifespan}: ${chance} (från ${bridge.input.stopAge} år). 0 = modellens egen.`,
      `Chance of living to ${bridge.lifespan}: ${chance} (from age ${bridge.input.stopAge}). 0 = the model's own.`,
    );
  }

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
    for (const one of sourceButtons) one.button.classList.toggle("active", one.key === input.source);
    for (const one of lifespanButtons) one.button.classList.toggle("active", one.age === input.lifespan);
    // Typed amounts are the person's own; the model's are shown read-only, so
    // the box always holds the number the comparison was actually run on.
    for (const [box, value] of [
      [cardA.ownField, input.ownEarly],
      [cardB.ownField, input.ownLate],
    ] as const) {
      box.element.readOnly = input.source === "model";
      if (input.source === "own") box.setValue(value);
    }
    occFollows.checked = input.occFrom === OCC_FOLLOWS_CLAIM;
    occFromWrap(currentLang);
    (occFromField.element.closest(".field") as HTMLElement | null)?.toggleAttribute(
      "hidden",
      input.occFrom === OCC_FOLLOWS_CLAIM,
    );
    if (input.occFrom !== OCC_FOLLOWS_CLAIM) occFromField.setValue(input.occFrom);
    occYearsSelect.element.value = String(input.occYears);
    for (const one of occSourceButtons) one.button.classList.toggle("active", one.key === input.occSource);
    ownOccField.element.readOnly = input.occSource !== "own";
    if (input.occSource === "own") ownOccField.setValue(input.ownOcc);
    occCapitalField.element.readOnly = input.occSource !== "capital";
    if (input.occSource === "capital") occCapitalField.setValue(input.occCapital);
    savingsField.setValue(input.savings);
    spendField.setValue(input.spend);
    lifespanField.setValue(input.lifespan);
    sexSelect.element.value = String(input.sex);
  }

  // ---------------------------------------------------------------- views ---

  function compute(): Bridge | undefined {
    if (!context || !deaths) return undefined;
    // `input` is normalised on the way in, so the key and the runs are the
    // ones the comparison is about to be read at. Only the pot, the spending,
    // the lifespan, the sex or what is in the comparison moved: the runs
    // stand, and only the bridge arithmetic is done again -- which is the
    // whole point of the parts and the typed amounts being read afterwards.
    const key = bridgeRunsKey(input);
    const runs = cached && cached.key === key ? cached.runs : runClaims(input, context, deaths);
    cached = { key, runs };
    return compare(input, runs, deaths);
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

  /**
   * "Så räknas det": what the tab does, in the order somebody reading the
   * answer would ask it.
   *
   * Long, and deliberately so -- the figure above is a comparison of two
   * choices over thirty years, and the one question it always raises is what
   * is in it. Each section is a heading and either prose or points; the
   * numbers in it are read off the person being shown, not written into the
   * text, so it cannot drift from the run.
   */
  function renderNote(b: Bridge, l: Lang): HTMLElement {
    const box = panel(say(l, "Så räknas det", "How this is worked out"));
    const sv = l === "sv";
    const riktalder = riktalderOf(b.input.born);

    const section = (title: string, body: readonly string[], points: readonly string[] = []) => {
      box.body.append(h("h3", "pa-subhead", title));
      for (const text of body) box.body.append(h("p", "pa-note", text));
      if (points.length > 0) {
        const list = h("ul", "pa-points");
        for (const text of points) list.append(h("li", undefined, text));
        box.body.append(list);
      }
    };

    section(
      sv ? "Så fungerar räknaren" : "How the calculator works",
      sv
        ? [
            `För varje år från det att du slutar arbeta jämförs två val: den allmänna pensionen från en tidig ålder med ett mindre belopp (A, ${b.early.claimAge} år) eller från en senare ålder med ett större (B, ${b.late.claimAge} år). Allt annat är lika — samma utgifter, samma sparande och samma tjänstepension, om du inte väljer en egen ålder för den.`,
            `Att sluta arbeta före uttaget finns det ingen inställning för i arbetsboken: lönen upphör där pensionen börjar. Här görs det med en egen lönebana, nollställd från den ålder du slutar arbeta. Pensionsrätterna slutar tjänas in samma år och tjänstepensionens premier med dem, men pensionen börjar ändå först vid uttagsåldern.`,
          ]
        : [
            `For every year from when you stop working it compares two choices: the public pension from an early age with a smaller amount (A, age ${b.early.claimAge}) or from a later age with a larger one (B, age ${b.late.claimAge}). Everything else is the same — the same spending, savings and occupational pension, unless you give it an age of its own.`,
            `Stopping work before claiming has no setting in the workbook: the salary ends where the pension begins. Here it is done with an own salary path, zeroed from the age you stop working. Pension rights stop accruing that year and the occupational premiums with them, but the pension still starts at the claim age.`,
          ],
    );

    section(
      sv ? "Pengarna" : "The money",
      [],
      sv
        ? [
            "Pensionerna beskattas tillsammans. Det som fattas upp till utgifterna tas ur sparandet (ett ISK), skattefritt. Ett överskott sparas på samma konto.",
            "Uttagen görs mitt på året: sparandet växer ett halvår före uttaget och ett halvår efter, med din egen avkastning.",
            "Avkastningsskatten är arbetsbokens egen regel: statslåneräntan plus en procentenhet, lägst 1,25 procent, gånger 30 procent på ingående kapital över den skattefria nivån (300 000 kr från 2026).",
            "Tjänstepensionen betalas från den ålder och under den tid du väljer. Beloppet är modellens eget — kapitalet, avkastningsskatten på det och delningstalet för livsvarig utbetalning ligger i modellen, inte här — eller det du själv matar in, om du har ett besked att utgå från.",
            "Tar sparandet slut nollas det inte: det som inte kan täckas räknas som ett minus i kapitalet, så två val som båda tar slut ändå går att skilja åt.",
          ]
        : [
            "The pensions are taxed together. What is missing up to your spending is taken from the savings (an ISK), tax free. A surplus is saved on the same account.",
            "Withdrawals are made mid-year: the savings grow for half a year before the withdrawal and half a year after, at your own return.",
            "The yield tax is the workbook's own rule: the government borrowing rate plus one percentage point, at least 1.25 per cent, times 30 per cent of the opening capital above the tax-free level (300,000 kr from 2026).",
            "The occupational pension is paid from the age and for the period you choose. The amount is the model's own — the capital, the yield tax on it and the divisor for a lifelong payout are all in the model, not here — or the one you type in, if you have a statement to go by.",
            "If the savings run out they are not simply clipped at zero: what cannot be covered counts as a minus in the capital, so two choices that both run out can still be told apart.",
          ],
    );

    section(
      sv ? "Skatten" : "The tax",
      sv
        ? [
            `Skatten är Typfallsmodellens egen: grundavdrag efter ålder — det förhöjda från riktåldern plus ett år, ${riktalder + 1} år för den här årskullen — kommunalskatt och begravningsavgift på den beskattningsbara inkomsten, statlig skatt över skiktgränsen och public service-avgift. Inget jobbskatteavdrag, eftersom ingen lön betalas efter att du slutat arbeta. Allt är i fasta priser.`,
            "Det förhöjda grundavdraget beskattar samma pension lägre när du är äldre — vilket är en av anledningarna till att leva på skattefritt sparande de första åren och ta den skattepliktiga pensionen senare kan löna sig.",
            "Tar du bort en del ur jämförelsen, eller matar in egna belopp, räknas skatten om med den skattesats modellen kom fram till för just det året. Med alla delar i och modellens egna belopp är bruttot, skatten och nettot modellens, på kronan.",
          ]
        : [
            `The tax is Typfallsmodellen's own: the basic allowance by age — the higher one from the target retirement age plus one, ${riktalder + 1} for this cohort — municipal tax and burial fee on the taxable income, state tax above the threshold, and the public service fee. No earned income tax credit, since no salary is paid after you stop working. Everything is in fixed prices.`,
            "The higher basic allowance taxes the same pension less once you are older — which is one reason living on tax-free savings in the first years and taking the taxable pension later can pay off.",
            "If you leave a part out of the comparison, or type in your own amounts, the tax is reworked at the rate the model arrived at for that same year. With every part in and the model's own amounts, the gross, the tax and the net are the model's, to the krona.",
          ],
    );

    section(
      sv ? "Brytpunkt och avkastning på att vänta" : "Break-even and the return on waiting",
      [],
      sv
        ? [
            "Brytpunkt efter skatt: den första ålder då val B har lika mycket kapital kvar som val A, eller mer, med skatt och avkastning inräknad.",
            "Före skatt, utan avkastning: den ålder då summan av den allmänna pensionen i val B hinner ikapp val A — så som brytpunkten oftast beskrivs.",
            "Avkastning på att vänta: internräntan på skillnaden mellan valen — den pension du avstår medan du väntar mot den större pensionen sedan — om du lever till och med en viss ålder. Räknad efter skatt. Jämför den med avkastningen på ditt eget sparande: ligger den högre lönar det sig att vänta.",
            "Vägt med livslängden: skillnaden i kapital vid varje ålder, vägd med chansen att dö just det året. Ett plus betyder att det lönar sig att vänta i genomsnitt.",
          ]
        : [
            "Break-even after tax: the first age at which choice B has as much capital left as choice A, or more, with tax and returns counted.",
            "Before tax, no returns: the age at which the sum of the public pension in choice B catches up with choice A — the way the break-even is most often described.",
            "Return on waiting: the internal rate of return on the difference between the choices — the pension you give up while waiting against the larger pension later — if you live through a given age. After tax. Compare it with the return on your own savings: if it is higher, waiting pays off.",
            "Weighted by life expectancy: the difference in capital at each age, weighted by the chance of dying in that year. A plus means waiting pays off on average.",
          ],
    );

    section(
      sv ? "Livslängden" : "Life expectancy",
      [
        sv
          ? "Chansen att leva till en viss ålder kommer ur modellens egen dödlighetstabell — samma ettåriga dödsrisker per år, kön och ålder som delningstalen byggs av, inte en anpassad kurva. ”Alla” blandar kvinnors och mäns risker med andelen nyfödda pojkar, vilket är samma blandning de könsneutrala delningstalen görs av. Det är ett genomsnitt; din egen hälsa säger mer."
          : "The chance of living to an age comes from the model's own mortality table — the same one-year death risks by year, sex and age the divisors are built from, not a fitted curve. “All” blends women's and men's risks by the share of newborns who are boys, which is the same blend the sex-neutral divisors are made of. It is an average; your own health says more.",
      ],
    );

    section(
      sv ? "Beloppen" : "The amounts",
      sv
        ? [
            "Med ”Från Typfallsmodellen” räknas inkomstpension, premiepension, garantipension och inkomstpensionstillägg fram ur din lön med samma motor som Prognos: Pensionsmyndighetens Typfallsmodell, med historiska index, delningstal och arvsvinster. Väljer du ett avtal räknas tjänstepensionens kapital fram på samma sätt. Du väljer vilka delar som ska vara med i jämförelsen.",
            `Garantipension och inkomstpensionstillägg betalas tidigast från riktåldern (${riktalder} år) och prövas mot inkomstpensionen, så de följer inte uttagsåldern på samma sätt som de övriga delarna.`,
            "Med ”Mata in själv” används i stället de belopp du skriver in, per månad före skatt, från respektive uttagsålder. Beloppet är detsamma varje år i fasta priser. Allt annat — skatten, sparandet och livslängden — är fortfarande modellens.",
            "Tjänstepensionen kan anges på tre sätt: modellens eget belopp, ditt eget kapital, eller beloppet per månad. Ger du ett kapital — det du ser på ditt pensionsbesked, räknat till den ålder du slutar arbeta — skalas modellens egen utbetalning i proportion mot det kapital modellen själv byggt upp till samma år. Det är exakt när pensionen betalas ur ett kapital, alltså i premiebestämda avtal. I förmånsbestämda avtal (ITP 2, äldre KAP-KL och liknande) bestäms pensionen av slutlönen och inte av ett kapital, och då säger ett eget kapitalvärde inte så mycket.",
          ]
        : [
            "With “Use Typfallsmodellen” the income pension, premium pension, guarantee pension and income pension supplement are worked out from your salary with the same engine as the Forecast: the Swedish Pensions Agency's Typfallsmodellen, with historical indices, divisors and inheritance gains. If you pick an agreement, the occupational pension capital is worked out the same way. You choose which parts are in the comparison.",
            `The guarantee pension and the income pension supplement are paid from the target retirement age (${riktalder}) at the earliest and are tested against the income pension, so they do not follow the claim age the way the other parts do.`,
            "With “Enter them” the amounts you type are used instead, per month before tax, from each claim age. The amount is the same every year in fixed prices. Everything else — the tax, the savings and the lifespan — is still the model's.",
            "The occupational pension can be given three ways: the model's own amount, your own capital, or the amount per month. Give a capital — the one on your statement, as of the age you stop working — and the model's own payout is scaled in proportion to the capital the model itself built by that year. That is exact where the pension is paid out of a pot, which is to say in defined-contribution agreements. In defined-benefit ones (ITP 2, older KAP-KL and the like) the pension follows the final salary rather than a capital, and a capital of your own says little.",
          ],
    );

    section(
      sv ? "Ingår inte" : "Not included",
      [],
      sv
        ? [
            "Bostadstillägg räknas av modellen, men det bygger på modellens egna belopp — matar du in egna följer det inte med dem.",
            "Lön efter att du slutat arbeta, och nya pensionsrätter av den.",
            "Delvis uttag (25, 50 eller 75 procent), och att starta, stoppa och starta om den allmänna pensionen.",
            "Efterlevandeskydd och arv. En livsvarig pension lämnar ingenting att ärva.",
          ]
        : [
            "The housing supplement is worked out by the model, but on the model's own amounts — if you type your own in, it does not follow them.",
            "Pay after you stop working, and the pension rights it would earn.",
            "Taking part of the pension (25, 50 or 75 per cent), and starting, stopping and restarting the public pension.",
            "Survivor cover and inheritance. A lifelong pension leaves nothing to inherit.",
          ],
    );

    section(
      sv ? "Fliken själv" : "The tab itself",
      [
        sv
          ? "Allt är i fasta priser och ingenting diskonteras: en krona vid 90 väger lika tungt som en vid 70. Fliken har egna indata och följer inte formuläret till vänster; ”Hämta från Prognos” kopierar personen en gång. Skatteinställningar och löneprofil kommer från Avancerat."
          : "Everything is in fixed prices and nothing is discounted: a krona at 90 counts as much as one at 70. The tab has its own inputs and does not follow the form on the left; “Use the Forecast values” copies the person across once. Tax settings and the wage profile come from Advanced.",
      ],
    );

    return box.section;
  }

  // --------------------------------------------------------------- render ---

  function render(): void {
    const l = currentLang;
    bridge = compute();
    results.replaceChildren();
    if (!bridge) {
      drawParts(undefined, l);
      return;
    }
    const b = bridge;

    // The hints that read off the person, not the form.
    stopLabel(l);
    earlyLabel(l);
    lateLabel(l);
    spendLabel(l);
    lifespanLabel(l);

    // The form's own read-outs: what each choice pays, what waiting buys, and
    // the parts the comparison counts.
    if (input.source === "model") {
      cardA.ownField.setValue(Math.round(b.early.firstPublicMonthly));
      cardB.ownField.setValue(Math.round(b.late.firstPublicMonthly));
    }
    if (input.occSource !== "own") ownOccField.setValue(Math.round(b.late.firstOccMonthly));
    if (input.occSource !== "capital") occCapitalField.setValue(Math.round(b.modelOccCapital));
    ownOccLabel(l);
    occCapitalLabel(l);
    gainNote.textContent =
      b.monthlyGain === undefined || b.monthlyGainPerYear === undefined
        ? say(
            l,
            "Val A betalar ingenting att jämföra med.",
            "Choice A pays nothing to compare against.",
          )
        : say(
            l,
            `B ger ${share(Math.abs(b.monthlyGain), l)} ${b.monthlyGain >= 0 ? "mer" : "mindre"} i månaden, ${share(Math.abs(b.monthlyGainPerYear), l)} per år av väntan.`,
            `B pays ${share(Math.abs(b.monthlyGain), l)} ${b.monthlyGain >= 0 ? "more" : "less"} a month, ${share(Math.abs(b.monthlyGainPerYear), l)} per year of waiting.`,
          );
    drawParts(b, l);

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
