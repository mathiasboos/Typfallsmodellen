import { describe, expect, it } from "vitest";

import { contextFromSettings } from "@typfallsmodellen/engine";

import { loadDeathProbabilities } from "../src/deaths.js";
import {
  ALL_PARTS,
  BOUNDS,
  LIFELONG,
  PART_KEYS,
  OCC_FOLLOWS_CLAIM,
  SEX,
  bridgeRunsKey,
  computeBridge,
  defaultBridgeInput,
  normaliseBridge,
  occCapitalAt,
  runClaims,
  stopWorkingPath,
  survivalFrom,
  waitingReturn,
} from "../src/pensionBridge.js";
import type { BridgeInput } from "../src/pensionBridge.js";

const deaths = loadDeathProbabilities();
const shared = contextFromSettings(new Map(), {});

const input = (over: Partial<BridgeInput> = {}): BridgeInput =>
  normaliseBridge({
    ...defaultBridgeInput(),
    born: 1962,
    startWorkAge: 23,
    stopAge: 64,
    earlyAge: 64,
    lateAge: 70,
    occFrom: 64,
    occYears: LIFELONG,
    savings: 3_500_000,
    spend: 300_000,
    ...over,
  });

const bridgeFor = (over: Partial<BridgeInput> = {}) => computeBridge(input(over), shared, deaths);

describe("the stopped wage path", () => {
  const baseline = [
    { age: 14, income: 100_000, wage: 100_000 },
    { age: 30, income: 300_000, wage: 280_000 },
    { age: 63, income: 500_000, wage: 480_000 },
    { age: 64, income: 510_000, wage: 490_000 },
    { age: 70, income: 520_000, wage: 500_000 },
  ];

  it("keeps the years worked and zeroes every year from the age work stops", () => {
    expect(stopWorkingPath(baseline, 64)).toEqual([
      { age: 30, income: 300_000, wage: 280_000 },
      { age: 63, income: 500_000, wage: 480_000 },
      { age: 64, income: 0, wage: 0 },
      { age: 70, income: 0, wage: 0 },
    ]);
  });

  it("drops the ages an own path is never read at", () => {
    expect(stopWorkingPath(baseline, 64).some((r) => r.age < 15)).toBe(false);
  });
});

describe("normaliseBridge", () => {
  it("puts the ages in the order the question needs", () => {
    const n = normaliseBridge(input({ stopAge: 66, earlyAge: 62, lateAge: 61 }));
    expect(n.earlyAge).toBeGreaterThanOrEqual(n.stopAge);
    expect(n.lateAge).toBeGreaterThan(n.earlyAge);
  });

  it("never claims before the cohort may", () => {
    // 1962 may draw from 63; asking for 60 is moved up rather than run.
    expect(normaliseBridge(input({ born: 1962, stopAge: 60, earlyAge: 60 })).earlyAge).toBeGreaterThan(60);
  });

  it("keeps work from outlasting the claim, and the lifespan after the bridge", () => {
    const n = normaliseBridge(input({ startWorkAge: 40, stopAge: 35, lifespan: 50 }));
    expect(n.startWorkAge).toBeLessThan(n.stopAge);
    expect(n.lifespan).toBeGreaterThan(n.stopAge);
  });

  it("leaves the occupational pension following the claim where it is asked to", () => {
    expect(normaliseBridge(input({ occFrom: OCC_FOLLOWS_CLAIM })).occFrom).toBe(OCC_FOLLOWS_CLAIM);
  });
});

describe("the engine behind the bridge", () => {
  const b = bridgeFor();

  it("pays nothing from the public pension in the gap years", () => {
    for (const age of [64, 66, 69]) {
      expect(b.at(b.late, age)?.publicPension, `age ${age}`).toBe(0);
    }
    expect(b.at(b.late, 71)?.publicPension ?? 0).toBeGreaterThan(0);
  });

  it("pays the earlier claim from its own age", () => {
    expect(b.at(b.early, 65)?.publicPension ?? 0).toBeGreaterThan(0);
  });

  it("pays the later claim more, for life", () => {
    const early = b.at(b.early, 75)?.publicPension ?? 0;
    const late = b.at(b.late, 75)?.publicPension ?? 0;
    expect(late).toBeGreaterThan(early * 1.2);
  });

  it("stops earning pension rights when work stops, so claiming later is the only gain", () => {
    // Working to 70 instead of stopping at 64 must beat stopping at 64 and
    // claiming at 70 -- six more years of contributions on top of the delay.
    const stopped = bridgeFor({ stopAge: 64, lateAge: 70 });
    const worked = bridgeFor({ stopAge: 70, earlyAge: 70, lateAge: 71 });
    expect(worked.at(worked.early, 75)?.publicPension ?? 0).toBeGreaterThan(
      stopped.at(stopped.late, 75)?.publicPension ?? 0,
    );
  });

  it("lets the occupational pension pay for the bridge, or wait with the claim", () => {
    const helping = bridgeFor({ occFrom: 64 });
    const waiting = bridgeFor({ occFrom: OCC_FOLLOWS_CLAIM });
    expect(helping.at(helping.late, 66)?.occupational ?? 0).toBeGreaterThan(0);
    expect(waiting.at(waiting.late, 66)?.occupational ?? 0).toBe(0);
  });
});

describe("the bridge itself", () => {
  const b = bridgeFor();

  it("draws the gap years out of the savings in the later claim, and not in the earlier", () => {
    const late = b.at(b.late, 66);
    const early = b.at(b.early, 66);
    expect(late?.drawn ?? 0).toBeGreaterThan(0);
    // The earlier claim's pensions cover most of the year, so it draws less.
    expect(early?.drawn ?? 0).toBeLessThan(late?.drawn ?? 0);
  });

  it("counts what the bridge costs as what it drew before the pension started", () => {
    const drawn = b.late.rows.filter((r) => r.age < b.late.claimAge).reduce((s, r) => s + r.drawn, 0);
    expect(b.bridgeCost).toBeCloseTo(drawn, 6);
  });

  it("leaves the later claim with less capital at first and more in the end", () => {
    expect(b.at(b.late, 70)!.capital).toBeLessThan(b.at(b.early, 70)!.capital);
    expect(b.at(b.late, 95)!.capital).toBeGreaterThan(b.at(b.early, 95)!.capital);
  });

  it("breaks even where the later claim catches up, and not before", () => {
    expect(b.breakEven).toBeDefined();
    const at = b.at(b.late, b.breakEven!)!.capital - b.at(b.early, b.breakEven!)!.capital;
    const before = b.at(b.late, b.breakEven! - 1)!.capital - b.at(b.early, b.breakEven! - 1)!.capital;
    expect(at).toBeGreaterThanOrEqual(-0.5);
    expect(before).toBeLessThan(0);
  });

  it("carries a shortfall rather than clipping it, so two broke choices still differ", () => {
    const broke = bridgeFor({ savings: 200_000, spend: 600_000 });
    const last = broke.late.rows[broke.late.rows.length - 1]!;
    expect(broke.late.runsOut).toBeDefined();
    expect(last.pot).toBe(0);
    expect(last.capital).toBeLessThan(0);
  });

  it("never spends more than the goal, and saves what is over", () => {
    for (const r of b.early.rows) {
      expect(r.drawn + r.net - r.surplus + r.shortfall).toBeCloseTo(r.spend, 4);
    }
  });

  it("reads the lifespan off the model when none is typed", () => {
    expect(bridgeFor({ lifespan: 0 }).lifespan).toBe(Math.round(b.modelExpectedLifespan));
    expect(bridgeFor({ lifespan: 90 }).lifespan).toBe(90);
  });
});

describe("the return on waiting", () => {
  it("is the rate that makes the flows worth nothing today", () => {
    // Give up 100 a year for two years, then get 110 a year for ten.
    const flows = [-100, -100, ...Array.from({ length: 10 }, () => 110)];
    const r = waitingReturn(flows)!;
    const npv = flows.reduce((s, f, t) => s + f / (1 + r) ** t, 0);
    expect(Math.abs(npv)).toBeLessThan(1e-6);
  });

  it("says nothing where waiting never pays at all", () => {
    expect(waitingReturn([-100, -100, -100])).toBeUndefined();
  });

  it("rises the longer the person lives", () => {
    const b = bridgeFor();
    const at = (age: number) => b.returns[b.late.rows.findIndex((r) => r.age === age)];
    const early = at(80);
    const late = at(95);
    expect(early).toBeDefined();
    expect(late!).toBeGreaterThan(early!);
  });
});

describe("the chance of being alive", () => {
  const survival = survivalFrom(1962, 64, SEX.both, deaths);

  it("starts at one and only falls", () => {
    expect(survival(64)).toBe(1);
    let previous = 1;
    for (let age = 64; age <= 105; age += 1) {
      const now = survival(age);
      expect(now).toBeLessThanOrEqual(previous + 1e-12);
      expect(now).toBeGreaterThanOrEqual(0);
      previous = now;
    }
  });

  it("gives women the better odds the table does", () => {
    const women = survivalFrom(1962, 64, SEX.woman, deaths)(90);
    const men = survivalFrom(1962, 64, SEX.man, deaths)(90);
    const both = survival(90);
    expect(women).toBeGreaterThan(men);
    expect(both).toBeGreaterThan(men);
    expect(both).toBeLessThan(women);
  });
});

describe("what the comparison counts", () => {
  const full = bridgeFor();

  it("leaves the model's own gross, tax and net untouched with every part in", () => {
    // The parts and the typed amounts are read after the run, so the shipped
    // case must come out of the new path exactly as it did out of the old.
    const only = bridgeFor({ parts: { ip: true, pp: true, garp: true, ptillagg: true } });
    expect(only.at(only.late, 75)).toEqual(full.at(full.late, 75));
  });

  it("drops a part from the pension and from the tax with it", () => {
    const without = bridgeFor({ parts: { ...ALL_PARTS, pp: false } });
    // Read in the first whole year, which is the one `firstParts` splits.
    const age = full.late.claimAge + 1;
    const a = full.at(full.late, age)!;
    const b = without.at(without.late, age)!;
    const premium = full.late.firstParts.pp * 12;
    expect(premium).toBeGreaterThan(0);
    expect(a.publicPension - b.publicPension).toBeCloseTo(premium, -2);
    expect(b.tax).toBeLessThan(a.tax);
    // Taxed at the rate the model found for that year: the net falls by the
    // part less its share of the tax, never by more than the part itself.
    expect(a.net - b.net).toBeLessThan(premium);
    expect(a.net - b.net).toBeGreaterThan(0);
  });

  it("reads an empty set as the whole pension rather than as nothing", () => {
    const none = normaliseBridge(input({ parts: { ip: false, pp: false, garp: false, ptillagg: false } }));
    expect(none.parts).toEqual(ALL_PARTS);
  });

  it("splits the first year by part, and the parts add up to what the choice pays", () => {
    const sum = PART_KEYS.reduce((s, k) => s + full.late.firstParts[k], 0);
    expect(sum).toBeCloseTo(full.late.firstPublicMonthly, 6);
    expect(full.late.firstParts.ip).toBeGreaterThan(full.late.firstParts.pp);
  });
});

describe("amounts of one's own", () => {
  const own = bridgeFor({ source: "own", ownEarly: 20_000, ownLate: 30_000 });

  it("pays what was typed, from each choice's own claim age", () => {
    expect(own.at(own.early, own.early.claimAge + 1)?.publicPension).toBe(20_000 * 12);
    expect(own.at(own.late, own.late.claimAge + 1)?.publicPension).toBe(30_000 * 12);
    expect(own.at(own.late, own.late.claimAge - 1)?.publicPension).toBe(0);
  });

  it("keeps the occupational pension and the tax the model's", () => {
    const model = bridgeFor({ occFrom: 64 });
    const typed = bridgeFor({ occFrom: 64, source: "own", ownEarly: 20_000, ownLate: 30_000 });
    expect(typed.at(typed.late, 66)?.occupational).toBe(model.at(model.late, 66)?.occupational);
    expect(typed.at(typed.late, 75)?.tax).toBeGreaterThan(0);
  });

  it("is clamped to the amounts a field may hold", () => {
    expect(normaliseBridge(input({ ownEarly: -5, ownLate: 9_000_000 })).ownEarly).toBe(0);
    expect(normaliseBridge(input({ ownLate: 9_000_000 })).ownLate).toBe(BOUNDS.ownMonthly.max);
  });
});

describe("what waiting buys a month", () => {
  it("says it as a share of the earlier claim and as a rate per year waited", () => {
    const b = bridgeFor({ earlyAge: 64, lateAge: 70 });
    const ratio = b.late.firstPublicMonthly / b.early.firstPublicMonthly;
    expect(b.monthlyGain).toBeCloseTo(ratio - 1, 9);
    expect(b.monthlyGainPerYear).toBeCloseTo(ratio ** (1 / 6) - 1, 9);
    expect(b.monthlyGain!).toBeGreaterThan(b.monthlyGainPerYear!);
  });

  it("says nothing where the earlier claim pays nothing to compare against", () => {
    const b = bridgeFor({ source: "own", ownEarly: 0, ownLate: 30_000 });
    expect(b.monthlyGain).toBeUndefined();
    expect(b.monthlyGainPerYear).toBeUndefined();
  });
});

describe("the runs the comparison is read from", () => {
  it("are the same runs whatever is in the comparison, so only the reading changes", () => {
    const one = bridgeRunsKey(input());
    expect(bridgeRunsKey(input({ parts: { ...ALL_PARTS, garp: false } }))).toBe(one);
    expect(bridgeRunsKey(input({ source: "own", ownEarly: 1_000, ownLate: 2_000 }))).toBe(one);
    // The claim ages are the runs themselves, so those do change it.
    expect(bridgeRunsKey(input({ lateAge: 71 }))).not.toBe(one);
  });
});

describe("an occupational pension of one's own", () => {
  const typed = (over: Partial<BridgeInput> = {}) =>
    bridgeFor({ occSource: "own", ownOcc: 10_000, occFrom: 64, ...over });

  it("pays what was typed, over the period and from the age chosen", () => {
    const b = typed({ occYears: 5 });
    expect(b.at(b.late, 64)?.occupational).toBe(120_000);
    expect(b.at(b.late, 68)?.occupational).toBe(120_000);
    expect(b.at(b.late, 69)?.occupational).toBe(0);
  });

  it("runs to the end when the payout is lifelong", () => {
    const b = typed({ occYears: LIFELONG });
    expect(b.at(b.late, 95)?.occupational).toBe(120_000);
  });

  it("follows each choice's own claim age where it is asked to", () => {
    const b = typed({ occFrom: OCC_FOLLOWS_CLAIM, occYears: LIFELONG });
    expect(b.at(b.early, b.early.claimAge)?.occupational).toBe(120_000);
    expect(b.at(b.late, b.late.claimAge - 1)?.occupational).toBe(0);
    expect(b.at(b.late, b.late.claimAge)?.occupational).toBe(120_000);
  });

  it("leaves the allmän pension and the model's own tax rate alone", () => {
    const model = bridgeFor({ occFrom: 64 });
    const b = typed();
    const age = 75;
    expect(b.at(b.late, age)?.publicPension).toBe(model.at(model.late, age)?.publicPension);
    // The gross moved with the occupational pension, and the tax with the gross.
    const mine = b.at(b.late, age)!;
    expect(mine.tax / mine.gross).toBeCloseTo(
      model.at(model.late, age)!.tax / model.at(model.late, age)!.gross,
      9,
    );
  });

  it("quotes the model's own first whole year until one is typed", () => {
    const model = bridgeFor({ occFrom: 64, occYears: LIFELONG });
    expect(model.late.firstOccMonthly).toBeGreaterThan(0);
    expect(typed({ occYears: LIFELONG }).late.firstOccMonthly).toBe(10_000);
  });

  it("is the same runs either way", () => {
    expect(bridgeRunsKey(input({ occSource: "own", ownOcc: 10_000 }))).toBe(bridgeRunsKey(input()));
  });
});

describe("an occupational capital of one's own", () => {
  const model = bridgeFor({ occFrom: 64, occYears: LIFELONG });
  const capital = model.modelOccCapital;

  it("reads the capital the model built by the year work stops", () => {
    expect(capital).toBeGreaterThan(100_000);
    // The same pot the portfolio shows, in the units the rest of the tab is in.
    expect(capital).toBeCloseTo(occCapitalAt(runClaims(input(), shared, deaths).late.result, 64), 6);
  });

  it("changes nothing while the capital is the model's own", () => {
    const same = bridgeFor({ occFrom: 64, occYears: LIFELONG, occSource: "capital", occCapital: capital });
    expect(same.at(same.late, 75)?.occupational).toBeCloseTo(model.at(model.late, 75)!.occupational, 6);
  });

  it("scales the pension in proportion to the capital", () => {
    const half = bridgeFor({
      occFrom: 64,
      occYears: LIFELONG,
      occSource: "capital",
      occCapital: Math.round(capital / 2),
    });
    for (const age of [66, 75, 95]) {
      expect(half.at(half.late, age)!.occupational, `age ${age}`).toBeCloseTo(
        model.at(model.late, age)!.occupational / 2,
        -1,
      );
    }
    expect(half.late.firstOccMonthly).toBeCloseTo(model.late.firstOccMonthly / 2, -1);
  });

  it("pays nothing from an occupational pension of nought", () => {
    const none = bridgeFor({ occFrom: 64, occSource: "capital", occCapital: 0 });
    expect(none.at(none.late, 75)?.occupational).toBe(0);
    expect(none.at(none.late, 75)!.publicPension).toBe(model.at(model.late, 75)!.publicPension);
  });

  it("leaves the allmän pension and the tax rate where they were", () => {
    const half = bridgeFor({ occFrom: 64, occSource: "capital", occCapital: Math.round(capital / 2) });
    const a = model.at(model.late, 75)!;
    const b = half.at(half.late, 75)!;
    expect(b.publicPension).toBe(a.publicPension);
    expect(b.tax / b.gross).toBeCloseTo(a.tax / a.gross, 9);
  });

  it("is the same runs either way", () => {
    expect(bridgeRunsKey(input({ occSource: "capital", occCapital: 1_000_000 }))).toBe(bridgeRunsKey(input()));
  });
});
