import { expect, it } from "vitest";
import { proposalDisplay } from "./index.ts";

it("shows a proposal from an agent only while the person is idle, and one the person asked for on request", () => {
  expect(proposalDisplay({})).toBe("automatic");
  expect(proposalDisplay({ asked: true })).toBe("explicit");
});

it("puts the shown proposal on a newer version, or its revision, in its place", () => {
  for (const asked of [false, true]) {
    expect(proposalDisplay({ relation: "shown", asked })).toBe("replace");
    expect(proposalDisplay({ relation: "revision", asked })).toBe("replace");
  }
});

it("keeps the shown proposal up to date during an accept and lets every other proposal wait", () => {
  expect(proposalDisplay({ relation: "shown", accepting: true })).toBe("replace");
  for (const relation of ["revision", "other"] as const)
    for (const asked of [false, true]) expect(proposalDisplay({ relation, asked, accepting: true })).toBe("wait");
});
