import { createChart } from "@ptica/extension-chart";
import { createEmptyDeck, createFrame, createSlide } from "@ptica/extension-office/model";

/** 公開のpython-pptx BubbleChart例と同じX・Y・大きさ。比較用の最小の文書。
 * https://github.com/scanny/python-pptx/blob/278b47b1dedd5b46ee84c286e77cdfb0bf4594be/docs/user/charts.rst
 */
export function bubbleDeck() {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createChart("bubble", createFrame(914400, 914400, 5486400, 4114800), {
        kind: "bubble",
        title: "",
        categories: ["0.7", "1.8", "2.6"],
        xValues: [0.7, 1.8, 2.6],
        legend: "none",
        series: [
          {
            name: "系列1",
            values: [2.7, 3.2, 0.8],
            bubbleSizes: [10, 4, 8],
            bubbleInvertIfNegative: false,
            color: { kind: "rgb", value: "4472C4" },
          },
        ],
      }),
    ]),
  );
  return deck;
}
