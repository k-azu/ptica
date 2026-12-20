import { readdirSync, readFileSync } from "node:fs";
import { expect, it } from "vitest";

// Each measured fixture names where it came from, or the digest of the input it was measured from (AGENTS.md).
it("records where each visual fixture came from", () => {
  const directory = new URL("./fixtures/", import.meta.url);
  const missing = readdirSync(directory)
    .filter((name) => name.endsWith(".json"))
    .filter((name) => {
      const fixture = JSON.parse(readFileSync(new URL(name, directory), "utf8")) as Record<string, unknown>;
      return !["source", "pptxSha256", "referenceSha256"].some((key) => typeof fixture[key] === "string");
    });
  expect(missing).toEqual([]);
});
