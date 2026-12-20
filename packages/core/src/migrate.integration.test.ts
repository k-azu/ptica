import { createEmptyDeck, migrateDeck, SCHEMA_VERSION } from "@ptica/core";
import { expect, it } from "vitest";
import { MIGRATIONS } from "./migrate.ts";

const earlier = Array.from({ length: SCHEMA_VERSION - 1 }, (_, i) => i + 1);

it("declares for each earlier schema version whether its documents still open", () => {
  // Raising SCHEMA_VERSION fails here until MIGRATIONS reads the version before it or marks it "unsupported".
  expect(Object.keys(MIGRATIONS).map(Number)).toEqual(earlier);
  // A version can stop opening only with every version before it, since reading goes through each migration after it.
  const lastUnsupported = earlier.findLast((version) => MIGRATIONS[version] === "unsupported") ?? 0;
  expect(earlier.filter((version) => version <= lastUnsupported && MIGRATIONS[version] !== "unsupported")).toEqual([]);
});

it("opens a document of each earlier version that has a migration and refuses the others", () => {
  for (const version of earlier) {
    const read = () => migrateDeck({ ...createEmptyDeck(), schemaVersion: version });
    if (MIGRATIONS[version] === "unsupported")
      expect(read, `version ${version}`).toThrow(expect.objectContaining({ code: "unsupported-schema-version" }));
    else expect(read(), `version ${version}`).toEqual(createEmptyDeck());
  }
});
