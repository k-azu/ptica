// The language of the user requests. A request asks for new text in its own language, and the graders expect that text.
// The fixture documents stay in English, so a request quotes their existing text as it is.
export const LANGUAGES = ["en", "ja"] as const;
export type Language = (typeof LANGUAGES)[number];

export const phrases = {
  en: {
    chartTitle: "Monthly inquiries",
    months: ["January", "February", "March", "April"],
    note: "Review again in July.",
    tableHeaders: ["Code", "Units"],
    flowLabel: "Resolve",
    briefingTitle: "Service handover",
    briefingLeft: "Owner\nService desk",
    briefingRight: "Deadline\nFriday",
    heading: "Support outlook",
    reviewHeading: "Support review",
    closingThanks: "Thank you.",
    closingQuestions: "Any questions?",
    weeklyNote: "Updated weekly.",
    monthlyNote: "Updated monthly.",
    bothSlidesNote: "Reviewed 2026-12",
    deskNote: "Checked by the service desk.",
    stepsNote: "Next steps",
  },
  ja: {
    chartTitle: "月別の問い合わせ",
    months: ["1月", "2月", "3月", "4月"],
    note: "7月に再確認する。",
    tableHeaders: ["コード", "数量"],
    flowLabel: "解決",
    briefingTitle: "サービスの引き継ぎ",
    briefingLeft: "担当\nサービスデスク",
    briefingRight: "期限\n金曜日",
    heading: "サポートの見通し",
    reviewHeading: "サポートの振り返り",
    closingThanks: "ありがとうございました。",
    closingQuestions: "ご質問はありますか。",
    weeklyNote: "毎週更新します。",
    monthlyNote: "毎月更新します。",
    bothSlidesNote: "2026-12 確認済み",
    deskNote: "サービスデスクが確認しました。",
    stepsNote: "次のステップ",
  },
} as const satisfies Record<Language, Record<string, string | readonly string[]>>;
export type Phrases = (typeof phrases)[Language];
