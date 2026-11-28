import { it } from "vitest";
import { generateFixture, manifest, verifyBytes, verifyInventory } from "./fixtures.ts";
import { packageInventory, sourceInventory } from "./probe.ts";

const generated = (await manifest()).flatMap((fixture) =>
  fixture.source.kind === "download" ? [] : [{ fixture, source: fixture.source }],
);
it.each(generated)("recreates the pinned input and both inventories for $fixture.id", ({ fixture, source }) => {
  const bytes = generateFixture(source);
  verifyBytes(fixture, bytes);
  verifyInventory(fixture, sourceInventory(bytes));
  verifyInventory({ ...fixture, expected: { ...fixture.expected, ...fixture.packageExpected } }, packageInventory(bytes));
});
