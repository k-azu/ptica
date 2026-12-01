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
} from "@ptica/extension-office/model";

export function bulletDeck() {
  const deck = createEmptyDeck();
  deck.assets.push({ id: "gradient", kind: "image", uri: "asset:gradient", mimeType: "image/png", pixelWidth: 64, pixelHeight: 64 });
  const bullets: Bullet[] = [
    {
      kind: "number",
      scheme: "alphaUcPeriod",
      startAt: 3,
      size: 80000,
      color: { kind: "rgb", value: "CC0000" },
      font: { kind: "name", value: "Arial" },
    },
    { kind: "number", scheme: "alphaUcPeriod", startAt: 3 },
    { kind: "number", scheme: "alphaUcPeriod", startAt: 1, restart: true, sizePoints: 1200 },
    { kind: "number", scheme: "alphaUcPeriod", startAt: 1 },
    { kind: "image", assetId: "gradient", size: 75000 },
    { kind: "char", char: "✓", size: 100000, sizePoints: 1800 },
  ];
  deck.slides.push(
    createSlide("s", [
      createTextBox(
        "t",
        createFrame(points(40), points(40), points(600), points(400)),
        createTextBody(
          bullets.map((bullet) =>
            createParagraph([createTextRun("項目\t12.3")], {
              bullet,
              marginLeft: points(24),
              indent: -points(18),
              spaceBefore: { kind: "points", value: 300 },
              spaceAfter: { kind: "percent", value: 50000 },
              defaultTabSize: points(36),
              tabs: [{ position: points(180), align: "decimal" }],
            }),
          ),
        ),
      ),
    ]),
  );
  return deck;
}
