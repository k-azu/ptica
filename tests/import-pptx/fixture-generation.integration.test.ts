import { it } from "vitest";
import { verifyImport } from "./conversion-check.ts";
import { generateFixture, manifest, verifyBytes } from "./fixtures.ts";

const generated = (await manifest()).flatMap((fixture) =>
  fixture.source.kind === "download" ? [] : [{ fixture, source: fixture.source }],
);
it.each(generated)("imports the pinned content and media for $fixture.id", ({ fixture, source }) => {
  const bytes = generateFixture(source);
  verifyBytes(fixture, bytes);
  verifyImport(fixture, bytes);
});
