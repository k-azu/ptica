import { beforeAll, describe, it } from "vitest";
import { verifyImport } from "./conversion-check.ts";
import { generateFixture, manifest, verifyBytes } from "./fixtures.ts";

const generated = (await manifest()).flatMap((fixture) =>
  fixture.source.kind === "download" ? [] : [{ fixture, source: fixture.source }],
);
describe.each(generated)("$fixture.id", ({ fixture, source }) => {
  let bytes: Uint8Array;
  beforeAll(() => {
    bytes = generateFixture(source);
    verifyBytes(fixture, bytes);
  });

  it("imports the pinned content and media", () => {
    verifyImport(fixture, bytes);
  });
});
