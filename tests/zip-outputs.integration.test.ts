import { execFileSync } from "node:child_process";
import { fileURLToPath } from "node:url";
import { beforeAll, expect, it } from "vitest";

// Runs the writers in child processes with different time zones.
// It takes over a second in a full run, so give it room under concurrent load.
const HEAVY_TEST_TIMEOUT = 15_000;

function zipDigests(timeZone: string) {
  const fixture = fileURLToPath(new URL("./fixtures/zip-outputs.ts", import.meta.url));
  return JSON.parse(
    execFileSync(process.execPath, [fixture], {
      encoding: "utf8",
      env: { ...process.env, TZ: timeZone },
    }),
  ) as Record<string, string>;
}

let utc: ReturnType<typeof zipDigests>;
beforeAll(() => {
  utc = zipDigests("UTC");
});

it.each(["Asia/Tokyo", "America/Los_Angeles"])(
  "writes the same document, presentation and workbook bytes in %s and UTC",
  { timeout: HEAVY_TEST_TIMEOUT },
  (zone) => {
    expect(zipDigests(zone)).toEqual(utc);
  },
);
