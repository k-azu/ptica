import { describe, expect, it } from "vitest";
import { createEmptyDeck } from "./factory.ts";
import { headerFooterSettings, slideHeaderFooterKinds } from "./header-footer.ts";

describe("フッターと日付の設定欄の入力", () => {
  it("省いた値は現在の設定を引き継ぎ、自動の日付には今日の表示を入れる", () => {
    const current = { footer: { enabled: true, text: "社外秘" }, date: { enabled: true, mode: "fixed" as const, text: "2026/1/2" } };
    expect(headerFooterSettings(current, { footerEnabled: false, dateEnabled: true }, "2026/11/22")).toEqual({
      footer: { enabled: false, text: "社外秘" },
      date: { enabled: true, mode: "fixed", text: "2026/1/2" },
    });
    expect(headerFooterSettings(current, { footerEnabled: true, dateEnabled: true, dateMode: "auto" }, "2026/11/22").date).toEqual({
      enabled: true,
      mode: "auto",
      text: "2026/11/22",
    });
  });

  it("設定がない文書は空から始め、固定へ切り替えた直後は今日の日付から始める", () => {
    expect(
      headerFooterSettings(undefined, { footerEnabled: true, footerText: "部外秘", dateEnabled: true, dateMode: "fixed" }, "2026/11/22"),
    ).toEqual({
      footer: { enabled: true, text: "部外秘" },
      date: { enabled: true, mode: "fixed", text: "2026/11/22" },
    });
  });

  it("スライドごとに切り替えられるのは、文書で有効にし文字がある種類だけ", () => {
    const deck = createEmptyDeck();
    expect(slideHeaderFooterKinds(deck)).toEqual([]);
    deck.headerFooter = { footer: { enabled: true, text: "社外秘" }, date: { enabled: true, mode: "auto", text: "" } };
    expect(slideHeaderFooterKinds(deck)).toEqual(["footer"]);
    deck.headerFooter.date.text = "2026/11/22";
    expect(slideHeaderFooterKinds(deck)).toEqual(["footer", "date"]);
  });
});
