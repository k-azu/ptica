import { describe, expect, it } from "vitest";
import { judgeDifferences, type KnownDifference } from "./known-differences.ts";
import {
  applicableRecords,
  checkReferenceFormat,
  comparisonExitCode,
  type ReferencePolicy,
  referencePolicy,
  verdictPasses,
  visualVerdict,
} from "./reference-policy.ts";

describe("PowerPoint参照の優先順位", () => {
  it("指定しない場合はデスクトップ版の不一致で失敗する", () => {
    const policy = referencePolicy();
    expect(policy.kind).toBe("desktop");
    expect(comparisonExitCode(false, policy)).toBe(1);
    expect(comparisonExitCode(true, policy)).toBe(0);
  });
  it("Web版だけの不一致は主基準の合否に影響しない", () => {
    const desktop = referencePolicy("desktop");
    const web = referencePolicy("web");
    expect(web.required).toBe(false);
    expect(comparisonExitCode(true, desktop) || comparisonExitCode(false, web)).toBe(0);
    expect(comparisonExitCode(false, desktop) || comparisonExitCode(true, web)).toBe(1);
  });
  it("参照種類の誤指定を参考扱いにして見逃さない", () => {
    expect(() => referencePolicy("deskop")).toThrow("desktop, pdf or web");
  });
});

it("requires direct PowerPoint exports for desktop claims and keeps PDF differences actionable", () => {
  const pdf = referencePolicy("pdf");
  expect(() => checkReferenceFormat(referencePolicy(), false)).toThrow("exact PPTX");
  expect(() => checkReferenceFormat(referencePolicy(), true)).not.toThrow();
  expect(() => checkReferenceFormat(pdf, false)).not.toThrow();
  expect(() => checkReferenceFormat(pdf, true)).toThrow("PowerPoint export directory");
  expect(comparisonExitCode(false, pdf)).toBe(1);
});

describe("the verdict of a comparison", () => {
  const record: KnownDifference = { slideId: "s", kind: "drawing", atMost: 10, reason: "PowerPoint draws no arrow here." };
  const other: KnownDifference = { ...record, kind: "pixels" };
  const pipeline: ReferencePolicy = { kind: "pipeline", label: "self-test", required: true };
  const verdict = (policy: ReferencePolicy, amounts: number[], records: KnownDifference[], missingFonts: string[] = []) => {
    const observed = amounts.map((amount) => ({ slideId: "s", kind: "drawing" as const, amount }));
    const judgement = judgeDifferences(observed, applicableRecords(policy, records));
    return visualVerdict(policy, observed.length === 0, missingFonts, judgement);
  };

  it("passes desktop comparisons that match or have known differences only", () => {
    const desktop = referencePolicy("desktop");
    expect(verdict(desktop, [], [])).toBe("matched");
    expect(verdict(desktop, [10], [record])).toBe("known-differences");
    for (const result of ["matched", "known-differences"] as const) expect(comparisonExitCode(verdictPasses(result), desktop)).toBe(0);
    for (const result of ["different", "font-substitution"] as const) expect(comparisonExitCode(verdictPasses(result), desktop)).toBe(1);
  });
  it("fails for an unexpected, a worse and a resolved difference", () => {
    const desktop = referencePolicy("desktop");
    expect(verdict(desktop, [10], [])).toBe("different");
    expect(verdict(desktop, [11], [record])).toBe("different");
    expect(verdict(desktop, [10], [record, other])).toBe("different");
    expect(verdict(desktop, [], [record])).toBe("different");
  });
  it("fails for a mismatch that no difference explains", () => {
    expect(visualVerdict(referencePolicy(), false, [], judgeDifferences([], []))).toBe("different");
  });
  it.each([referencePolicy("pdf"), referencePolicy("web"), pipeline])("ignores the records of desktop PowerPoint for $kind", (policy) => {
    expect(verdict(policy, [10], [record])).toBe("different");
    expect(verdict(policy, [], [record])).toBe("matched");
  });
  it("reports substitute fonts before anything else", () => {
    const desktop = referencePolicy("desktop");
    expect(verdict(desktop, [], [], ["Missing face"])).toBe("font-substitution");
    expect(verdict(desktop, [10], [record], ["Missing face"])).toBe("font-substitution");
    expect(verdict(referencePolicy("pdf"), [10], [], ["Missing face"])).toBe("font-substitution");
  });
});
