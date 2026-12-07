/**
 * Pensionsbrygga: stop working now, draw the public pension later, live off the gap.
 *
 * The question none of the other tabs asks. "När ta ut pensionen?" compares
 * retirement ages where work and pension start together; this one pulls those
 * two apart. You stop working at one age and claim the public pension at
 * another, later one -- and the years in between are paid for out of savings
 * and, if you like, the occupational pension. That stretch is the bridge. It
 * costs capital, and it buys a permanently higher public pension, because the
 * delningstal is smaller the later you draw and the balance keeps being
 * indexed. Whether the trade is worth it depends on how long you live, which
 * is exactly what the model cannot know -- so the answer here, as in
 * `pensionAge.ts`, is a break-even age and a table of "if you live to D".
 *
 * **It is the engine that answers, not a copy of it.** The whole pension side
 * -- income pension and its delningstal, premium pension, garantipension,
 * inkomstpensionstillägg, the occupational pension's premiums and capital, and
 * the tax on all of it with the förhöjt grundavdrag -- is `run()`, once per
 * claim age. Two things the bridge needs are the engine's too: the yield tax
 * on the bridge pot is `AvkastningsskattKFISK`, the workbook's own rule with
 * its statslåneränta series and the 300 000 kr allowance, not a flat
 * approximation of it; and the chance of being alive at an age comes from the
 * model's own death-probability grid rather than a fitted curve. What is this
 * file's own is only the bridge arithmetic on top: a spending goal, what the
 * pot has to cover, and the comparison between the two choices.
 *
 * **Stopping work before claiming** is the one thing the model has no setting
 * for. `wages()` pays a salary from `wStart` to the retirement age and the
 * retirement age is when the pension starts, so the two cannot be separated
 * through `TypfallInput.retirementAge` alone. They can through `ownIncome`:
 * the wage path the model derives for this person, zeroed from the age work
 * stops. Pension rights then stop accruing that year (PGI reads `income`), the
 * occupational premiums stop with them (they read `wage`), and the pension
 * still starts at `retirementAge`, which is the claim age. It is the same
 * mechanism `salaryPath.ts`'s Deltid periods use, at nought per cent and open
 * ended, and it was checked against the engine before this tab was written:
 * claim at 64/67/70 having stopped at 64 pays 17 610 / 20 869 / 24 299 kr a
 * month, and the gap years pay nothing at all.
 *
 * `tjpPar` keeps the occupational pension on its own age, so it can either
 * help pay for the bridge (drawn from the day work stops) or wait with the
 * public pension. That is a real choice and the tab exposes it.
 *
 * Everything is in fixed prices, as in the other question-mark tabs, and
 * nothing is discounted: a krona at 90 counts as much as one at 70. Pure --
 * no DOM -- so the arithmetic is tested directly
 * (`apps/web/test/pensionBridge.test.ts`).
 */
import {
  AvkastningsskattKFISK,
  Scheme,
  contextFromSettings,
  defaultInput,
  lowestPensionAge,
  riktalderFor,
  run,
} from "@typfallsmodellen/engine";
import type {
  DeathProbabilities,
  ModelContext,
  MvaluesRow,
  OwnIncomeYear,
  SchemeId,
  TypfallInput,
  TypfallResult,
} from "@typfallsmodellen/engine";

import type { Lang } from "./i18n.js";

/** The last age the tab ever shows or sums to -- `pensionAge.ts`'s own bound. */
export const LAST_AGE = 110;

/** The first age an own income path is read at (`setup.ts`), so where it starts. */
const FIRST_OWN_AGE = 15;

/** Lifelong, for the occupational payout: `rng_Temp_Tjp_Uttag`'s own 0. */
export const LIFELONG = 0;

/** The payout periods the occupational pension is offered over, as "Hur länge räcker pensionen?" offers them. */
export const OCC_PAYOUTS: readonly number[] = [LIFELONG, 5, 10, 15, 20];

/** `occFrom`'s own 0: the occupational pension follows each choice's own claim age. */
export const OCC_FOLLOWS_CLAIM = 0;

/**
 * The parts of the allmän pension, as the comparison may leave them in or out.
 *
 * Four keys, not five: tilläggspension rides with the income pension, because
 * it is the same right earned under the old rules and the model pays them from
 * the same claim -- a person who has any cannot take one without the other.
 *
 * Leaving a part out is a question about *this comparison* ("what does waiting
 * do to the income pension alone?"), not a claim that the money does not
 * exist. It is also how the tab says what it cannot model: the garantipension
 * and the inkomstpensionstillägg are means-tested on everything else, so
 * reading the delay's effect on the income pension on its own is sometimes the
 * honest comparison.
 */
export const PART_KEYS = ["ip", "pp", "garp", "ptillagg"] as const;
export type PartKey = (typeof PART_KEYS)[number];
export type BridgeParts = Readonly<Record<PartKey, boolean>>;
export const ALL_PARTS: BridgeParts = { ip: true, pp: true, garp: true, ptillagg: true };

/** Where the allmän pension's amounts come from. */
export const SOURCES = ["model", "own"] as const;
export type BridgeSource = (typeof SOURCES)[number];

/**
 * The same for the occupational pension, which has a third way: its capital.
 *
 * A pension statement gives a capital, not a monthly amount, and what that
 * capital pays depends on the agreement's own interest and mortality
 * assumptions -- which are the model's, not this file's. So "capital" is not
 * arithmetic of its own: the model's own payout is scaled by the capital you
 * give over the capital the model built for the same date, which is exact
 * wherever the pension comes out of a pot. See `occScaleFor`.
 */
export const OCC_SOURCES = ["model", "capital", "own"] as const;
export type OccSource = (typeof OCC_SOURCES)[number];

/** One year's allmän pension, split the way the parts are offered. */
export function partAmounts(row: MvaluesRow): Readonly<Record<PartKey, number>> {
  return { ip: row.ip + row.tp, pp: row.pp, garp: row.garp, ptillagg: row.ptillagg };
}

/**
 * Whose mortality the chance of being alive is read with.
 *
 * 1 and 2 are the grid's own indices, and they are men and women in that
 * order -- `calculateDeltal` weights `lx[age][1]` by the share of newborns who
 * are boys (`packages/engine/src/pension/mortality.ts`). Getting it the other
 * way round is a silent error, since both give a plausible curve; a test pins
 * it.
 */
export const SEX = { both: 0, man: 1, woman: 2 } as const;
export type SexId = (typeof SEX)[keyof typeof SEX];

/**
 * The share of newborns who are boys, as `mortality.ts`'s own `SHARE_OF_BOYS`.
 *
 * Repeated rather than imported because it is not exported from the engine,
 * and weighting with it is what makes "Alla" here the same blend the model's
 * own unisex delningstal are built from -- a plain average would be a
 * different population.
 */
const SHARE_OF_BOYS = 0.5145;

export const BOUNDS = {
  stopAge: { min: 55, max: 80, step: 1 },
  claimAge: { min: 60, max: 85, step: 1 },
  occFrom: { min: 0, max: 85, step: 1 },
  savings: { min: 0, max: 50_000_000, step: 10_000 },
  spend: { min: 0, max: 2_000_000, step: 10_000 },
  lifespan: { min: 60, max: 105, step: 1 },
  startWorkAge: { min: 15, max: 40, step: 1 },
  monthlySalary: { min: 0, max: 1_000_000, step: 100 },
  ownMonthly: { min: 0, max: 500_000, step: 100 },
  occCapital: { min: 0, max: 50_000_000, step: 10_000 },
} as const;

export interface BridgeInput {
  readonly born: number;
  readonly startWorkAge: number;
  /** The age work stops: the last year worked is the one before it. */
  readonly stopAge: number;
  /** Choice A: claim the public pension early. */
  readonly earlyAge: number;
  /** Choice B: claim it later. */
  readonly lateAge: number;
  /** The occupational pension's own start age; `OCC_FOLLOWS_CLAIM` follows each claim age. */
  readonly occFrom: number;
  /** Years the occupational pension is paid over; `LIFELONG` is lifelong. */
  readonly occYears: number;
  /** The bridge pot (an ISK) when work stops, in the reference year's money. */
  readonly savings: number;
  /** What a year costs, after tax, in the reference year's money. */
  readonly spend: number;
  /** The age the person is gone at; 0 stands for the model's own expected lifespan. */
  readonly lifespan: number;
  readonly monthlySalary: number;
  /** Where the allmän pension's amounts come from: the model, or typed in. */
  readonly source: BridgeSource;
  /** Which parts of the allmän pension the comparison counts. */
  readonly parts: BridgeParts;
  /** Own mode: what the allmän pension pays a month before tax in choice A. */
  readonly ownEarly: number;
  /** The same for choice B. */
  readonly ownLate: number;
  /** Where the occupational pension's amount comes from: the model, a capital, or typed in. */
  readonly occSource: OccSource;
  /** Own mode: the occupational capital when work stops, in the reference year's prices. */
  readonly occCapital: number;
  /** Own mode: what the occupational pension pays a month before tax, over the period chosen. */
  readonly ownOcc: number;
  readonly scheme: SchemeId;
  readonly married: boolean;
  readonly sex: SexId;
  readonly yearlyInflation: number;
  readonly realGrowth: number;
  readonly realReturn: number;
}

export function defaultBridgeInput(): BridgeInput {
  const base = defaultInput();
  return {
    born: base.born,
    startWorkAge: base.startWorkAge,
    stopAge: 64,
    earlyAge: 64,
    lateAge: 70,
    occFrom: OCC_FOLLOWS_CLAIM,
    occYears: LIFELONG,
    savings: 3_500_000,
    spend: 300_000,
    lifespan: 0,
    monthlySalary: base.monthlySalary,
    source: "model",
    parts: ALL_PARTS,
    ownEarly: 0,
    ownLate: 0,
    occSource: "model",
    occCapital: 0,
    ownOcc: 0,
    scheme: Scheme.Itp1 as SchemeId,
    married: base.married,
    sex: SEX.both,
    yearlyInflation: base.yearlyInflation,
    realGrowth: base.realGrowth,
    realReturn: base.realReturn,
  };
}

/**
 * The ages put in the order the question needs them.
 *
 * The early claim is never before the cohort may draw at all, the late one is
 * always at least a year after it (otherwise there are not two choices to
 * compare), and work never stops after the early claim -- the bridge is the
 * stretch *after* work and *before* the pension, so a claim before work ends
 * would be a different question (drawing a pension while still earning), which
 * "Allmän pension" in Avancerat already covers.
 */
export function normaliseBridge(input: BridgeInput): BridgeInput {
  const clamp = (v: number, b: { min: number; max: number }) => Math.min(Math.max(Math.round(v), b.min), b.max);
  const floor = lowestPensionAge(input.born);
  const stopAge = clamp(input.stopAge, BOUNDS.stopAge);
  const earlyAge = Math.max(clamp(input.earlyAge, BOUNDS.claimAge), floor, stopAge);
  const lateAge = Math.min(Math.max(clamp(input.lateAge, BOUNDS.claimAge), earlyAge + 1), BOUNDS.claimAge.max);
  const occFrom = input.occFrom === OCC_FOLLOWS_CLAIM ? OCC_FOLLOWS_CLAIM : Math.max(clamp(input.occFrom, BOUNDS.occFrom), stopAge);
  const lifespan = input.lifespan === 0 ? 0 : Math.max(clamp(input.lifespan, BOUNDS.lifespan), stopAge + 1);
  return {
    ...input,
    stopAge,
    earlyAge,
    lateAge,
    occFrom,
    lifespan,
    startWorkAge: Math.min(clamp(input.startWorkAge, BOUNDS.startWorkAge), stopAge - 1),
    savings: Math.max(0, Math.round(input.savings)),
    spend: Math.max(0, Math.round(input.spend)),
    monthlySalary: clamp(input.monthlySalary, BOUNDS.monthlySalary),
    ownEarly: clamp(input.ownEarly, BOUNDS.ownMonthly),
    ownLate: clamp(input.ownLate, BOUNDS.ownMonthly),
    ownOcc: clamp(input.ownOcc, BOUNDS.ownMonthly),
    occCapital: clamp(input.occCapital, BOUNDS.occCapital),
    // Nothing in the comparison is no comparison, so an empty set reads as the
    // whole pension rather than a flat zero either choice would tie on.
    parts: PART_KEYS.some((k) => input.parts[k]) ? input.parts : ALL_PARTS,
  };
}

// ------------------------------------------------------------ the engine ---

/** The typfall, bar the claim age and the own income path the bridge needs. */
function person(input: BridgeInput): TypfallInput {
  return defaultInput({
    born: input.born,
    startWorkAge: input.startWorkAge,
    monthlySalary: input.monthlySalary,
    married: input.married,
    scheme: input.scheme,
    yearlyInflation: input.yearlyInflation,
    realGrowth: input.realGrowth,
    realReturn: input.realReturn,
  });
}

/**
 * The wage path the model derives, zeroed from the age work stops.
 *
 * Taken from a run at the *late* claim age so the derived path covers every
 * year either choice could work -- it is cut at `stopAge` either way, so which
 * run it came from cannot change a kronor of it, but a path that stopped short
 * would read as a lifetime of no income for the years it was missing.
 */
export function stopWorkingPath(baseline: readonly OwnIncomeYear[], stopAge: number): OwnIncomeYear[] {
  return baseline
    .filter((r) => r.age >= FIRST_OWN_AGE)
    .map((r) =>
      r.age >= stopAge
        ? { age: r.age, income: 0, wage: 0 }
        : { age: r.age, income: Math.round(r.income), wage: Math.round(r.wage) },
    );
}

/** One claim age's context: the occupational pension on its own age and payout. */
export function bridgeContext(shared: ModelContext, input: BridgeInput, claimAge: number): ModelContext {
  return contextFromSettings(new Map(), {
    ...shared,
    // Fixed prices and a yearly figure, as in every other question-mark tab.
    priceBasis: 1,
    chartEarningFactor: 1,
    tjpPar: input.occFrom === OCC_FOLLOWS_CLAIM ? claimAge : input.occFrom,
    tempTjpUttag: input.occYears,
  });
}

export interface ClaimRun {
  readonly claimAge: number;
  readonly result: TypfallResult;
  readonly rows: readonly MvaluesRow[];
}

/** `run()` once per claim age, on the same person and the same stopped wage path. */
export function runClaims(
  input: BridgeInput,
  shared: ModelContext,
  deaths: DeathProbabilities,
): { readonly early: ClaimRun; readonly late: ClaimRun; readonly modelExpectedLifespan: number } {
  const base = person(input);
  const baseline = run(
    { ...base, retirementAge: input.lateAge },
    bridgeContext(shared, input, input.lateAge),
    { deaths },
  );
  const ownIncome = stopWorkingPath(baseline.wagePath, input.stopAge);

  const one = (claimAge: number): ClaimRun => {
    const result = run({ ...base, retirementAge: claimAge, ownIncome }, bridgeContext(shared, input, claimAge), {
      deaths,
    });
    return { claimAge, result, rows: result.rows };
  };
  const early = one(input.earlyAge);
  return { early, late: one(input.lateAge), modelExpectedLifespan: early.result.lifeIncome.throughAge };
}

// --------------------------------------------------------- the simulation ---

export interface BridgeYear {
  readonly age: number;
  readonly year: number;
  /** Allmän pension before tax: income, supplementary and premium pension, garantipension and IPT. */
  readonly publicPension: number;
  /** The occupational pension before tax. */
  readonly occupational: number;
  readonly gross: number;
  readonly tax: number;
  /** After tax, benefits included -- what the pensions leave to live on. */
  readonly net: number;
  readonly benefits: number;
  /** What the year is meant to cost, after tax. */
  readonly spend: number;
  /** Taken out of the bridge pot, tax free. */
  readonly drawn: number;
  /** What the pot could not cover. */
  readonly shortfall: number;
  /** Put into the pot because the pensions paid more than the year costs. */
  readonly surplus: number;
  /** The yield tax the pot paid this year (`AvkastningsskattKFISK`). */
  readonly potTax: number;
  /** The pot at the year's end. */
  readonly pot: number;
  /** The pot less everything the bridge failed to cover: what the choices are compared on. */
  readonly capital: number;
  /** The public pension paid so far, before tax -- the simplest break-even's own measure. */
  readonly cumPublic: number;
  /** What the pensions have left to live on so far, after tax. */
  readonly cumNet: number;
}

export interface BridgeChoice {
  readonly claimAge: number;
  readonly rows: readonly BridgeYear[];
  /** The first age the pot could not pay the whole year, if any. */
  readonly runsOut?: number;
  /** What the pensions pay a month, after tax, the first whole year they are all running. */
  readonly settledMonthly: number;
  /** What the allmän pension pays a month before tax that same year, as the choice counts it. */
  readonly firstPublicMonthly: number;
  /** The same, split by part -- every part, whether or not it is in the comparison. */
  readonly firstParts: Readonly<Record<PartKey, number>>;
  /** What the occupational pension pays a month before tax, its first whole year. */
  readonly firstOccMonthly: number;
}

const partsOf = (row: MvaluesRow) => row.ip + row.tp + row.pp + row.garp + row.ptillagg;

/**
 * The occupational capital the model has built by the end of an age's year.
 *
 * Read off `result.ledger`, which carries each pot's own year and the exact
 * factor that puts it in the units the rest of the run is shown in -- fixed
 * prices here -- so it is the same money as every other figure on the tab.
 */
export function occCapitalAt(result: TypfallResult, age: number): number {
  const line = result.ledger.find((r) => r.age === age);
  return line ? line.pots.tjp.close * line.priceFactor : 0;
}

/**
 * What to multiply the model's own occupational pension by.
 *
 * The capital is given for the year work stops, which is the last year a
 * premium is paid, so from there on the pot only grows and is then divided --
 * both linear in the balance. Scaling the payout by the ratio of capitals is
 * therefore exact wherever the pension is paid out of that pot. It is not
 * exact for a defined-benefit agreement, where the pension follows the final
 * salary and the pot is only where the model books it; the tab says so.
 */
export function occScaleFor(input: BridgeInput, modelCapital: number): number {
  if (input.occSource !== "capital") return 1;
  return modelCapital > 0.5 ? input.occCapital / modelCapital : 0;
}

/**
 * The years the occupational pension is paid, for a choice.
 *
 * The same two settings the model is given (`tjpPar` and `tempTjpUttag`), read
 * here rather than off the rows, because a typed amount has no rows to read.
 * `LIFELONG` runs to the end.
 */
export function occWindow(input: BridgeInput, claimAge: number): { from: number; to: number } {
  const from = input.occFrom === OCC_FOLLOWS_CLAIM ? claimAge : input.occFrom;
  return { from, to: input.occYears === LIFELONG ? LAST_AGE : from + input.occYears - 1 };
}

/** The parts of a year's allmän pension the comparison counts. */
const selectedParts = (row: MvaluesRow, parts: BridgeParts): number => {
  const all = partAmounts(row);
  return PART_KEYS.reduce((sum, key) => sum + (parts[key] ? all[key] : 0), 0);
};

/**
 * One choice, year by year from the age work stops.
 *
 * The pensions and their tax are the engine's (`netto` is after tax, `bidrag`
 * is the housing supplement and the rest). What is missing up to the spending
 * goal comes out of the pot, which is tax free to draw on; a surplus goes into
 * it. The pot is drawn mid-year -- it grows half a year before the withdrawal
 * and half a year after -- which is the convention the drawdown in the
 * workbook's own private saving uses, and the yield tax is charged on the
 * opening balance, as `AvkastningsskattKFISK` expects.
 *
 * A year the pot cannot cover is not clipped at zero: the shortfall is carried
 * and subtracted from the capital, so two choices that both run out can still
 * be told apart by how badly.
 */
export interface SimulateOptions {
  /** Own mode: the allmän pension this choice pays a year from its claim age. */
  readonly ownYearly?: number;
  /** Capital mode: what the model's own occupational pension is multiplied by. */
  readonly occScale?: number;
  readonly toAge?: number;
}

export function simulate(input: BridgeInput, claim: ClaimRun, options: SimulateOptions = {}): BridgeChoice {
  const { ownYearly = 0, occScale = 1, toAge = LAST_AGE } = options;
  const rows: BridgeYear[] = [];
  const byAge = new Map(claim.rows.map((r) => [r.age, r] as const));
  const occ = occWindow(input, claim.claimAge);
  const growth = 1 + input.realReturn;
  const half = Math.sqrt(growth);
  let pot = input.savings;
  let shortfallSoFar = 0;
  let cumPublic = 0;
  let cumNet = 0;
  let runsOut: number | undefined;

  for (let age = input.stopAge; age <= toAge; age += 1) {
    const row = byAge.get(age);
    // What the model paid, and what this comparison counts instead of it: a
    // subset of the parts, or the amount typed in. The model's own gross has
    // the one swapped for the other, and is taxed at the rate the model worked
    // out for that year -- so with every part in and the model's own amounts
    // the gross, the tax and the net are the model's, to the krona.
    const paid = row ? partsOf(row) : 0;
    const publicPension =
      input.source === "own" ? (age >= claim.claimAge ? ownYearly : 0) : row ? selectedParts(row, input.parts) : 0;
    const modelOcc = row?.tjp ?? 0;
    const occupational =
      input.occSource === "own"
        ? age >= occ.from && age <= occ.to
          ? input.ownOcc * 12
          : 0
        : input.occSource === "capital"
          ? modelOcc * occScale
          : modelOcc;
    const benefits = row?.bidrag ?? 0;
    const modelGross = row?.brutto ?? 0;
    const modelTax = Math.max(0, modelGross - (row?.netto ?? 0));
    const gross = Math.max(0, modelGross - paid - modelOcc + publicPension + occupational);
    const tax = modelGross > 0 ? (modelTax / modelGross) * gross : 0;
    const net = gross - tax + benefits;

    const opening = pot;
    const potTax = AvkastningsskattKFISK(opening, Math.trunc(input.born) + age);
    // Half a year's growth before the money is needed, as the workbook draws.
    const available = Math.max(0, opening * half - potTax);
    const need = Math.max(0, input.spend - net);
    const drawn = Math.min(need, available);
    const shortfall = need - drawn;
    const surplus = Math.max(0, net - input.spend);
    pot = Math.max(0, (available - drawn + surplus) * half);
    if (shortfall > 0.5 && runsOut === undefined) runsOut = age;
    shortfallSoFar += shortfall;
    cumPublic += publicPension;
    cumNet += net;

    rows.push({
      age,
      year: Math.trunc(input.born) + age,
      publicPension,
      occupational,
      gross,
      tax,
      net,
      benefits,
      spend: input.spend,
      drawn,
      shortfall,
      surplus,
      potTax,
      pot,
      capital: pot - shortfallSoFar,
      cumPublic,
      cumNet,
    });
  }

  // The first year every part is running: the claim year itself can be a part
  // year in the model, so the one after it is what a monthly figure should read.
  const settled = rows.find((r) => r.age === claim.claimAge + 1) ?? rows[rows.length - 1];
  const settledRow = byAge.get(settled?.age ?? claim.claimAge + 1);
  const empty = { ip: 0, pp: 0, garp: 0, ptillagg: 0 } as const;
  const firstParts = settledRow ? partAmounts(settledRow) : empty;
  // The occupational pension has a start of its own, and its first year can be
  // a part year in the model, so the figure quoted is the year after it starts
  // where there is one.
  const firstOccAge = claim.rows.find((r) => r.tjp > 0)?.age;
  const firstOcc =
    firstOccAge === undefined
      ? 0
      : (byAge.get(firstOccAge + 1)?.tjp ?? 0) > 0
        ? (byAge.get(firstOccAge + 1)?.tjp ?? 0)
        : (byAge.get(firstOccAge)?.tjp ?? 0);
  return {
    claimAge: claim.claimAge,
    rows,
    ...(runsOut === undefined ? {} : { runsOut }),
    settledMonthly: (settled?.net ?? 0) / 12,
    firstPublicMonthly: (settled?.publicPension ?? 0) / 12,
    firstParts: Object.fromEntries(PART_KEYS.map((k) => [k, firstParts[k] / 12])) as Record<PartKey, number>,
    firstOccMonthly:
      (input.occSource === "own" ? input.ownOcc * 12 : input.occSource === "capital" ? firstOcc * occScale : firstOcc) /
      12,
  };
}

// ----------------------------------------------------------- the survival ---

/**
 * The chance of still being alive at each age, from the model's own grid.
 *
 * `DeathProbabilities.at` is a one-year risk by calendar year, sex and age --
 * the same table the delningstal are built from -- so the curve is the model's
 * rather than a fitted one. "Both" blends the two risks by the share of
 * newborns who are boys, which is what `calculateDeltal` does to build the
 * sex-neutral table the pension itself is divided by.
 */
export function survivalFrom(
  born: number,
  fromAge: number,
  sex: SexId,
  deaths: DeathProbabilities,
): (age: number) => number {
  const alive = new Map<number, number>();
  let p = 1;
  alive.set(fromAge, 1);
  for (let age = fromAge; age <= LAST_AGE; age += 1) {
    const year = Math.trunc(born) + age;
    const q =
      sex === SEX.both
        ? deaths.at(year, 1, age) * SHARE_OF_BOYS + deaths.at(year, 2, age) * (1 - SHARE_OF_BOYS)
        : deaths.at(year, sex as 1 | 2, age);
    p *= 1 - Math.min(1, Math.max(0, q));
    alive.set(age + 1, p);
  }
  return (age: number) => (age <= fromAge ? 1 : (alive.get(age) ?? 0));
}

// ---------------------------------------------------------- the comparison ---

/**
 * The internal rate of return on waiting, if the person lives through `age`.
 *
 * The flows are what the later claim gives up each year against what it pays
 * extra later. One sign change, so one root, and a bisection finds it. Returns
 * `undefined` where waiting never pays (every flow negative) and `Infinity`
 * where it never costs.
 */
export function waitingReturn(flows: readonly number[]): number | undefined {
  const npv = (r: number) => flows.reduce((s, f, t) => s + f / (1 + r) ** t, 0);
  if (flows.every((f) => f <= 0)) return undefined;
  if (npv(-0.99) < 0) return undefined;
  if (npv(1) > 0) return Number.POSITIVE_INFINITY;
  let lo = -0.99;
  let hi = 1;
  for (let i = 0; i < 80; i += 1) {
    const mid = (lo + hi) / 2;
    if (npv(mid) > 0) lo = mid;
    else hi = mid;
  }
  return (lo + hi) / 2;
}

export interface Bridge {
  readonly input: BridgeInput;
  readonly early: BridgeChoice;
  readonly late: BridgeChoice;
  /** The lifespan the verdict is read at: `input.lifespan`, or the model's own rounded. */
  readonly lifespan: number;
  /** The model's own expected lifespan, unrounded, for a field's hint. */
  readonly modelExpectedLifespan: number;
  /** The occupational capital the model built by the year work stops. */
  readonly modelOccCapital: number;
  readonly survival: (age: number) => number;
  /** The first age the later claim has as much capital left as the earlier, or more. */
  readonly breakEven?: number;
  /** The same counting only the public pension before tax and no return -- the usual telling. */
  readonly simpleBreakEven?: number;
  /** The capital difference at each age, weighted by the chance of dying that year. */
  readonly expected: number;
  /** The return on waiting at each age, after tax; indexed as the rows are. */
  readonly returns: readonly (number | undefined)[];
  /** What the bridge costs out of the pot: drawn before the late claim starts paying. */
  readonly bridgeCost: number;
  /** How much more a month, before tax, the later claim pays the first year -- a share of the earlier. */
  readonly monthlyGain?: number;
  /** The same as a yearly rate over the years waited, which is how a delay is usually quoted. */
  readonly monthlyGainPerYear?: number;
  readonly at: (choice: BridgeChoice, age: number) => BridgeYear | undefined;
}

export function compare(
  input: BridgeInput,
  runs: { early: ClaimRun; late: ClaimRun; modelExpectedLifespan: number },
  deaths: DeathProbabilities,
): Bridge {
  // The capital the model built by the year work stops, which the capital
  // typed in is read against. Taken from the late run, as the wage path is:
  // nothing before the earlier claim differs between the two.
  const modelOccCapital = occCapitalAt(runs.late.result, input.stopAge);
  const occScale = occScaleFor(input, modelOccCapital);
  const early = simulate(input, runs.early, { ownYearly: input.ownEarly * 12, occScale });
  const late = simulate(input, runs.late, { ownYearly: input.ownLate * 12, occScale });
  const lifespan = input.lifespan > 0 ? input.lifespan : Math.round(runs.modelExpectedLifespan);
  const survival = survivalFrom(input.born, input.stopAge, input.sex, deaths);
  const at = (choice: BridgeChoice, age: number) => choice.rows.find((r) => r.age === age);

  let breakEven: number | undefined;
  let simpleBreakEven: number | undefined;
  const returns: (number | undefined)[] = [];
  const flows: number[] = [];
  for (const [i, row] of late.rows.entries()) {
    const a = early.rows[i];
    if (a === undefined) break;
    flows.push(row.net - a.net);
    if (row.age >= input.lateAge) {
      returns.push(waitingReturn(flows));
      if (breakEven === undefined && row.capital >= a.capital - 0.5) breakEven = row.age;
      if (simpleBreakEven === undefined && row.cumPublic >= a.cumPublic - 0.5) simpleBreakEven = row.age;
    } else {
      returns.push(undefined);
    }
  }

  let expected = 0;
  for (const [i, row] of late.rows.entries()) {
    const a = early.rows[i];
    if (a === undefined) continue;
    const dies = i === late.rows.length - 1 ? survival(row.age) : survival(row.age) - survival(row.age + 1);
    expected += dies * (row.capital - a.capital);
  }

  const bridgeCost = late.rows
    .filter((r) => r.age < input.lateAge)
    .reduce((sum, r) => sum + r.drawn, 0);

  // What waiting buys a month, said twice: as a share of the earlier claim and
  // as the yearly rate that share works out to over the years waited.
  const waited = late.claimAge - early.claimAge;
  const ratio = early.firstPublicMonthly > 0.5 ? late.firstPublicMonthly / early.firstPublicMonthly : undefined;
  const monthlyGain = ratio === undefined ? undefined : ratio - 1;
  const monthlyGainPerYear = ratio === undefined || waited <= 0 ? undefined : ratio ** (1 / waited) - 1;

  return {
    input,
    early,
    late,
    lifespan,
    modelExpectedLifespan: runs.modelExpectedLifespan,
    modelOccCapital,
    survival,
    ...(breakEven === undefined ? {} : { breakEven }),
    ...(simpleBreakEven === undefined ? {} : { simpleBreakEven }),
    expected,
    returns,
    bridgeCost,
    ...(monthlyGain === undefined ? {} : { monthlyGain }),
    ...(monthlyGainPerYear === undefined ? {} : { monthlyGainPerYear }),
    at,
  };
}

/** The whole tab, from an input: the runs and the comparison. */
export function computeBridge(input: BridgeInput, shared: ModelContext, deaths: DeathProbabilities): Bridge {
  const normalised = normaliseBridge(input);
  return compare(normalised, runClaims(normalised, shared, deaths), deaths);
}

/** What a set of runs is valid for: everything the engine reads, not the budget or the lifespan. */
export function bridgeRunsKey(input: BridgeInput): string {
  const {
    savings: _s,
    spend: _b,
    lifespan: _l,
    sex: _x,
    source: _src,
    parts: _p,
    ownEarly: _oa,
    ownLate: _ob,
    occSource: _os,
    ownOcc: _oo,
    occCapital: _oc,
    ...rest
  } = input;
  return JSON.stringify(rest);
}

// ----------------------------------------------------------------- labels ---

const say = (l: Lang, sv: string, en: string) => (l === "sv" ? sv : en);

const PART_NAMES: Record<PartKey, (l: Lang) => string> = {
  ip: (l) => say(l, "Inkomstpension", "Income pension"),
  pp: (l) => say(l, "Premiepension", "Premium pension"),
  garp: (l) => say(l, "Garantipension", "Guarantee pension"),
  ptillagg: (l) => say(l, "Inkomstpensionstillägg", "Income pension supplement"),
};

export function partName(key: PartKey, lang: Lang): string {
  return PART_NAMES[key](lang);
}

export function occPayoutName(years: number, lang: Lang): string {
  return years === LIFELONG ? say(lang, "Livsvarigt", "Lifelong") : say(lang, `${years} år`, `${years} years`);
}

export function riktalderOf(born: number): number {
  return riktalderFor(born);
}

export function earliestClaim(born: number): number {
  return lowestPensionAge(born);
}
