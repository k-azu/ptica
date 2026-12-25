// @vitest-environment happy-dom
import { createEmptyDeck, createParagraph, createTextStyle, type Paragraph } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { bulletProperties } from "./bullet-properties.ts";

it("記号・番号の色とフォントを本文と同じ設定へ戻せる。文字本文は変更しない", () => {
  const root = document.createElement("div"),
    theme = createEmptyDeck().theme;
  let p = createParagraph([], {
    bullet: {
      kind: "number",
      scheme: "arabicPeriod",
      startAt: 1,
      color: { kind: "rgb", value: "FF0000" },
      font: { kind: "name", value: "Arial" },
    },
  });
  const render = () => {
    root.replaceChildren();
    bulletProperties(
      root,
      () => ({ paragraph: p, style: createTextStyle() }),
      theme,
      (props) => {
        p = { ...p, ...props };
      },
    );
  };
  const change = (label: string, value: string) => {
    render();
    const field = root.querySelector<HTMLSelectElement>(`[aria-label="${label}"]`)!;
    field.value = value;
    field.dispatchEvent(new Event("change", { bubbles: true }));
  };
  change("記号・番号の色", "text");
  change("記号・番号のフォント", "text");
  expect(p.bullet).toEqual({ kind: "number", scheme: "arabicPeriod", startAt: 1 });
  change("開始番号", "8");
  expect(p.bullet).toMatchObject({ startAt: 8, restart: true });
  change("番号の継続", "false");
  expect(p.bullet).toMatchObject({ restart: false });
  expect(p.inlines).toEqual([]);
});
it("サイズ単位の変更は本文に対する実サイズを保つ", () => {
  const root = document.createElement("div"),
    theme = createEmptyDeck().theme;
  let props: Partial<Paragraph> = {};
  const p = createParagraph([], { bullet: { kind: "char", char: "•", size: 75000 } });
  bulletProperties(
    root,
    () => ({ paragraph: p, style: createTextStyle({ size: 2000 }) }),
    theme,
    (patch) => {
      props = patch;
    },
  );
  const field = root.querySelector<HTMLSelectElement>('[aria-label="記号・番号の大きさの単位"]')!;
  field.value = "points";
  field.dispatchEvent(new Event("change", { bubbles: true }));
  expect(props.bullet).toMatchObject({ sizePoints: 1500 });
});

it("大きい黒丸を候補から選べ、既存のサイズと本文位置を変えない", () => {
  const root = document.createElement("div");
  const p = createParagraph([], { bullet: { kind: "char", char: "•", size: 125000 }, marginLeft: 400000, indent: -200000 });
  let props: Partial<Paragraph> = {};
  bulletProperties(
    root,
    () => ({ paragraph: p, style: createTextStyle() }),
    createEmptyDeck().theme,
    (patch) => {
      props = patch;
    },
  );
  const field = root.querySelector<HTMLSelectElement>('[aria-label="記号の候補"]')!;
  expect([...field.options].find((o) => o.value === "●")?.textContent).toContain("大きい黒丸");
  field.value = "●";
  field.dispatchEvent(new Event("change", { bubbles: true }));
  expect(props).toEqual({ bullet: { kind: "char", char: "l", font: { kind: "name", value: "Wingdings" }, size: 125000 } });
});

it("PowerPointの黒丸を候補として識別し、別の記号や本文フォントへ戻すと専用コードを残さない", () => {
  const root = document.createElement("div");
  const theme = createEmptyDeck().theme;
  const p = createParagraph([], {
    bullet: {
      kind: "char",
      size: 100000,
      char: "\uf06c",
      font: { kind: "name", value: "Wingdings" },
      sizePoints: 1800,
      color: { kind: "rgb", value: "CC0000" },
    },
  });
  for (const [label, value, char] of [
    ["記号の候補", "•", "•"],
    ["独自の記号", "◆", "◆"],
    ["記号・番号のフォント", "text", "●"],
  ]) {
    root.replaceChildren();
    let props: Partial<Paragraph> = {};
    bulletProperties(
      root,
      () => ({ paragraph: p, style: createTextStyle() }),
      theme,
      (patch) => {
        props = patch;
      },
    );
    expect(root.querySelector<HTMLSelectElement>('[aria-label="記号の候補"]')!.value).toBe("●");
    const field = root.querySelector<HTMLInputElement>(`[aria-label="${label}"]`)!;
    field.value = value!;
    field.dispatchEvent(new Event("change", { bubbles: true }));
    expect(props.bullet).toEqual({
      kind: "char",
      size: 100000,
      char,
      ...(value === "•" ? { font: { kind: "name", value: "Arial" } } : {}),
      sizePoints: 1800,
      color: { kind: "rgb", value: "CC0000" },
    });
  }
});

it("既存のUnicode黒丸を読み込むだけではPowerPoint用の設定へ変換しない", () => {
  const root = document.createElement("div");
  const p = createParagraph([], { bullet: { kind: "char", char: "●", size: 100000 } });
  let props: Partial<Paragraph> = {};
  bulletProperties(
    root,
    () => ({ paragraph: p, style: createTextStyle() }),
    createEmptyDeck().theme,
    (patch) => {
      props = patch;
    },
  );
  expect(root.querySelector<HTMLSelectElement>('[aria-label="記号の候補"]')!.value).toBe("custom");
  const field = root.querySelector<HTMLInputElement>('[aria-label="記号・番号の大きさ"]')!;
  field.value = "150";
  field.dispatchEvent(new Event("change", { bubbles: true }));
  expect(props.bullet).toEqual({ kind: "char", char: "●", size: 150000 });
});

it("小さい黒丸の候補はArialにし、別の候補へ切り替えると指定を解除する", () => {
  const root = document.createElement("div");
  let p = createParagraph([], { bullet: { kind: "char", char: "●", size: 125000 } });
  for (const symbol of ["•", "◆"]) {
    root.replaceChildren();
    bulletProperties(
      root,
      () => ({ paragraph: p, style: createTextStyle() }),
      createEmptyDeck().theme,
      (props) => {
        p = { ...p, ...props };
      },
    );
    const field = root.querySelector<HTMLSelectElement>('[aria-label="記号の候補"]')!;
    field.value = symbol;
    field.dispatchEvent(new Event("change", { bubbles: true }));
    expect(p.bullet).toEqual({
      kind: "char",
      char: symbol,
      size: 125000,
      ...(symbol === "•" ? { font: { kind: "name", value: "Arial" } } : {}),
    });
  }
});
