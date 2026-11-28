// テキストボックスの記号位置・本文開始位置・折り返しをPowerPointのPNG出力と比較する。
import {
  type Bullet,
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  points,
} from "../../packages/extension-office/src/model.ts";

export const deck = createEmptyDeck();
deck.theme.fonts.major = { latin: "Arial", eastAsian: "メイリオ" };
deck.theme.fonts.minor = { latin: "Arial", eastAsian: "メイリオ" };
export const requiredFonts = ["Arial", "メイリオ", "Wingdings"];
export const images: Record<string, Uint8Array> = {};
export const cases: { id: string; page: number; x: number; y: number; size: number; text: string }[] = [];
const markers: Exclude<Bullet, { kind: "none" }>[] = [
  ...["•", "●", "○", "■", "◆", "✓", "→"].map((char) => ({ kind: "char" as const, char, size: 100000 })),
  { kind: "char", char: "l", font: { kind: "name", value: "Wingdings" }, size: 100000 },
  ...(
    [
      ["arabicPeriod", 12345],
      ["arabicParenR", 12345],
      ["romanUcPeriod", 38],
      ["romanLcPeriod", 38],
      ["alphaUcPeriod", 27],
      ["alphaLcPeriod", 27],
      ["circleNumDbPlain", 12],
    ] as const
  ).map(([scheme, startAt]) => ({ kind: "number" as const, scheme, startAt, size: 100000 })),
];
function add(
  bullet: Bullet,
  level: number,
  size: number,
  marginLeft: number,
  indent: number,
  text = "Body alpha beta gamma delta epsilon zeta eta theta.",
) {
  const index = cases.length;
  const page = Math.floor(index / 6);
  const x = 24 + (index % 2) * 480;
  const y = 12 + Math.floor((index % 6) / 2) * 174;
  const id = `bullet-${index}`;
  if (!deck.slides[page]) deck.slides.push(createSlide(`bullets-${page}`, []));
  deck.slides[page]!.elements.push(
    createTextBox(
      id,
      createFrame(points(x), points(y), points(432), points(160)),
      createTextBody(
        [
          createParagraph([createTextRun(text, { size })], {
            bullet,
            level,
            marginLeft: points(marginLeft),
            indent: points(indent),
          }),
        ],
        { insets: { left: 0, right: 0, top: 0, bottom: 0 } },
      ),
    ),
  );
  cases.push({ id, page, x, y, size, text });
}
for (const bullet of markers) {
  for (let level = 0; level < 9; level++) {
    const margin = 24 + level * 18;
    add(bullet, level, 1200, margin, -18);
    add(bullet, level, 2400, margin, -6);
    add({ ...bullet, size: 150000 }, level, 2800, margin, -18);
  }
  for (const indent of [-72, 0, 6]) add(bullet, 0, 2400, 48, indent);
}
for (const bullet of markers)
  for (let level = 0; level < 9; level++)
    add(bullet, level, 2400, 24 + level * 18, -6, "本文の開始位置と折り返しを確認します。記号を変えても位置を保ちます。");
export const caseIds = cases.map((c) => c.id);
