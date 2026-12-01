import { writeFileSync } from "node:fs";
import { serverURL, test } from "../fixtures.ts";

test("終了処理の検証", async ({ request }) => {
  await request.get(serverURL("playground"));
  writeFileSync(process.env.PTICA_LIFECYCLE_ENTERED!, "テストを開始しました");
  if (process.env.PTICA_LIFECYCLE_MODE === "failure") throw new Error("意図した検証失敗");
  if (process.env.PTICA_LIFECYCLE_MODE === "timeout") {
    test.setTimeout(1_000);
    await new Promise(() => {});
  }
});

test("失敗の後も独立した検証を実行する", async ({ request }) => {
  await request.get(serverURL("playground"));
  writeFileSync(`${process.env.PTICA_LIFECYCLE_ENTERED!}.continued`, "後続のテストを実行しました");
});
