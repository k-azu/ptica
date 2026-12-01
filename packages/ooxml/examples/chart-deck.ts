import { chartFromTsv, createChart } from "@ptica/extension-chart";
import { addConnector, createEmptyDeck, createFrame, createShape, createSlide, Editor } from "@ptica/extension-office/model";
export function chartDeck() {
  const deck = createEmptyDeck();
  for (const kind of ["bar", "line", "pie"] as const)
    deck.slides.push(
      createSlide(kind, [
        createChart(
          `chart-${kind}`,
          createFrame(600000, 400000, 11000000, 6000000),
          chartFromTsv(
            kind === "pie" ? "項目\t売上\nA\t10\nB\t20\nC\t15" : "項目\t売上\t利益\nA\t10\t-2\nB\t20\t5\nC\t15\t3",
            kind,
            "売上と利益",
          ),
        ),
      ]),
    );
  deck.slides.push(
    createSlide("diagram", [
      createShape("a", "rect", createFrame(1000000, 1000000, 2000000, 1000000)),
      createShape("b", "ellipse", createFrame(6000000, 3000000, 2000000, 1000000)),
    ]),
  );
  const editor = new Editor(deck);
  editor.transact({ operations: addConnector(editor.deck, "elbow", "a", "b", "elbow") });
  return editor.deck;
}
