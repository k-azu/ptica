import { describe, expect, it } from "vitest";
import { checkReferenceFormat, comparisonExitCode, referencePolicy, visualVerdict } from "./reference-policy.ts";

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

it("separates comparable desktop mismatches from measurements using substitute fonts", () => {
  const desktop = referencePolicy("desktop");
  expect(visualVerdict(desktop, true, [])).toBe("matched");
  expect(visualVerdict(desktop, false, [])).toBe("different");
  expect(visualVerdict(desktop, true, ["Missing face"])).toBe("font-substitution");
  expect(visualVerdict(referencePolicy("pdf"), false, ["Missing face"])).toBe("font-substitution");
});
