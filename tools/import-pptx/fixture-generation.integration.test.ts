import { it } from "vitest";
import { generateFixture, manifest, verifyBytes, verifyInventory } from "./fixtures.ts";
import { probe } from "./probe.ts";

const generated = (await manifest("all")).flatMap((fixture) =>
  fixture.source.kind === "download" ? [] : [{ fixture, source: fixture.source }],
);
it.each(generated)("recreates the pinned input and both inventories for $fixture.id", ({ fixture, source }) => {
  const bytes = generateFixture(source);
  verifyBytes(fixture, bytes);
  verifyInventory(fixture, probe(bytes).inventory!);
  verifyInventory({ ...fixture, expected: { ...fixture.expected, ...fixture.packageExpected } }, probe(bytes, "package").inventory!);
});
