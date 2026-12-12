import assert from "node:assert/strict";
import { mkdirSync } from "node:fs";
import { changeChartKind } from "@ptica/drawingml/chart";
import { isChartElement } from "@ptica/extension-chart";
import { insertSmartArtNode, smartArtExtension } from "@ptica/extension-smartart";
import { Editor, ExtensionRegistry } from "../../../packages/extension-office/src/app-api.ts";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  type Deck,
} from "../../../packages/extension-office/src/model.ts";
import { bubbleDeck } from "../../../packages/ooxml/examples/bubble-deck.ts";
import { smartArtDeck } from "../../../packages/ooxml/examples/smartart-deck.ts";
import { revealEditorControl } from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1500, height: 1100 } });
test("feature-panel-check", async ({ page }) => {
  const errors: string[] = [];
  page.on("pageerror", (error) => errors.push(error.message));
  await page.goto(serverURL("playground"));
  await page.waitForFunction(() => !!window.playground);
  const art = new Editor(smartArtDeck(), { extensions: smartArtExtension.model });
  for (let i = 1; i < 3; i++) {
    const result = art.transact({ operations: insertSmartArtNode(art.deck, "diagram", `item${i}`, i, "計画と実行・継続的な改善") });
    assert.ok(result.ok, JSON.stringify(result));
  }
  const bubble = bubbleDeck();
  const chart = bubble.slides[0]!.elements[0]!;
  assert.ok(isChartElement(chart));
  chart.data.series = Array.from({ length: 3 }, (_, i) => ({
    ...structuredClone(chart.data.series[0]!),
    name: `${["国内", "海外", "新規"][i]}事業の売上・成長性`,
  }));
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createTextBox(
        "text",
        createFrame(1000000, 1000000, 4000000, 3000000),
        createTextBody([createParagraph([createTextRun("日本語とEnglish")])], {
          vertical: "wordArtVertRtl",
          autofit: { kind: "shrinkText", fontScale: 80000 },
        }),
      ),
      createShape("gradient", "rect", createFrame(1000000, 1000000, 4000000, 3000000), {
        fill: {
          kind: "gradient",
          angle: 0,
          scaled: true,
          tileRect: { left: 0, top: 0, right: -100000, bottom: 0 },
          stops: [
            { position: 0, color: { kind: "rgb", value: "1122CC" } },
            { position: 100000, color: { kind: "rgb", value: "FF4488" } },
          ],
        },
      }),
      createShape("image", "rect", createFrame(1000000, 1000000, 4000000, 3000000), {
        fill: { kind: "image", assetId: "asset", crop: { left: 0, top: 0, right: 0, bottom: 0 } },
      }),
      createShape("curve", "rect", createFrame(1000000, 1000000, 4000000, 3000000), {
        customGeometry: {
          adjustments: [],
          guides: [],
          handles: [],
          connections: [],
          rect: ["l", "t", "r", "b"],
          paths: [
            {
              w: "100",
              h: "100",
              commands: [
                ["moveTo", "0", "100"],
                ["cubicBezTo", "20", "20", "80", "20", "100", "100"],
              ],
            },
          ],
        },
      }),
    ]),
  );
  deck.assets.push({ id: "asset", kind: "image", mimeType: "image/png", uri: "asset", pixelWidth: 2, pixelHeight: 2 });
  const scatter = structuredClone(bubble);
  const scatterElement = scatter.slides[0]!.elements[0]!;
  assert.ok(isChartElement(scatterElement));
  scatterElement.data = changeChartKind(scatterElement.data, "scatter");
  const styled = structuredClone(scatter);
  const styledElement = styled.slides[0]!.elements[0]!;
  assert.ok(isChartElement(styledElement));
  styledElement.data.style = { legacy: 18, modern: 118 };
  const cases: [string, Deck, string, string][] = [
    ["smartart", art.deck, "diagram", "データ"],
    ["bubble", bubble, "bubble", "スタイル"],
    ["text", deck, "text", "テキスト"],
    ["gradient", deck, "gradient", "スタイル"],
    ["image", deck, "image", "スタイル"],
    ["freeform", deck, "curve", "スタイル"],
    ["bubble-data", bubble, "bubble", "データ"],
    ["scatter-data", scatter, "bubble", "データ"],
    ["chart-style", styled, "bubble", "スタイル"],
  ];
  mkdirSync("out/feature-panel", { recursive: true });
  for (const theme of ["light", "dark"]) {
    await page.evaluate((theme) => {
      const style = document.body.style;
      for (const [name, value] of Object.entries(
        theme === "dark"
          ? {
              "editor-background": "#22272e",
              "sideBar-background": "#252526",
              "input-background": "#313134",
              foreground: "#eeeeee",
              descriptionForeground: "#b5b5bd",
              "panel-border": "#454b55",
            }
          : {},
      ))
        style.setProperty(`--vscode-${name}`, value);
    }, theme);
    for (const width of [240, 320]) {
      await page.locator(".ptica-editor").evaluate((el, width) => (el as HTMLElement).style.setProperty("--pg-right", `${width}px`), width);
      for (const [name, model, id, tab] of cases) {
        await page.evaluate(
          ({ model, id }) => {
            const p = window.playground;
            p.replaceDocument(model, {});
            p.canvas.select([id]);
          },
          { model, id },
        );
        await page.getByRole("tab", { name: tab, exact: true }).click();
        const panel = page.locator(
          `.pg-properties [data-inspector-tab="${tab === "データ" ? "data" : tab === "テキスト" ? "text" : "style"}"]`,
        );
        if (name === "smartart") {
          const text = page.getByLabel("SmartArtの項目1", { exact: true });
          assert.ok((await text.boundingBox())!.width >= (await panel.boundingBox())!.width - 1, "SmartArt本文はパネルの全幅で編集できる");
          const up = (await page.getByRole("button", { name: "項目2を上へ", exact: true }).boundingBox())!;
          const down = (await page.getByRole("button", { name: "項目2を下へ", exact: true }).boundingBox())!;
          const remove = (await page.getByRole("button", { name: "項目2を削除", exact: true }).boundingBox())!;
          assert.equal(up.y, down.y);
          assert.equal(up.y, remove.y);
        }
        if (name === "image") {
          assert.equal(await page.getByLabel("横の倍率（%）", { exact: true }).isVisible(), false, "タイル無効時に設定欄を見せない");
          await (await revealEditorControl(page, page.getByLabel("画像をタイル状に並べる", { exact: true }))).check();
        }
        if (name.endsWith("-data")) {
          const data = page.getByLabel("グラフのデータ(TSV)", { exact: true });
          assert.equal(await data.getAttribute("wrap"), "off", "折り返しでデータの列を崩さない");
          const help = panel.locator(".pg-field-help");
          assert.ok(await help.isVisible(), "列の意味とキーボード操作を画面上で確認できる");
          assert.ok((await help.textContent())!.includes(name === "bubble-data" ? "X・Y・大きさ" : "X・Y"));
          assert.equal(await data.getAttribute("aria-describedby"), await help.getAttribute("id"));
          await data.focus();
          await page.keyboard.press("Escape");
          await page.keyboard.press("Tab");
          assert.equal(await data.evaluate((node) => node === document.activeElement), false, "データ欄からキーボードで移動できる");
        }
        for (const details of await panel.locator("details.pg-details").all())
          await details.evaluate((el) => ((el as HTMLDetailsElement).open = true));
        if (name === "bubble") {
          const seriesName: string = chart.data.series[0]!.name;
          assert.equal(await page.getByLabel(`${seriesName}の値を表示`, { exact: true }).isVisible(), false);
          await page.getByLabel(`${seriesName}のラベル設定`, { exact: true }).selectOption("custom");
          await page.getByLabel(`${seriesName}の値を表示`, { exact: true }).waitFor({ state: "visible" });
        }
        const layout = await panel.evaluate((root) => {
          const box = root.getBoundingClientRect();
          const controls = [...root.querySelectorAll<HTMLElement>("input,select,textarea,button")].filter((el) => {
            const r = el.getBoundingClientRect();
            return r.width > 0 && r.height > 0;
          });
          return {
            overflow: root.scrollWidth > root.clientWidth,
            outside: controls
              .filter((el) => {
                const r = el.getBoundingClientRect();
                return r.left < box.left - 1 || r.right > box.right + 1;
              })
              .map((el) => el.getAttribute("aria-label")),
            clipped: controls
              .filter(
                (el): el is HTMLSelectElement =>
                  el.tagName === "SELECT" && el.getAttribute("aria-label") !== "フォント" && !el.hasAttribute("data-ptica-font"),
              )
              .filter((el) => {
                const ctx = document.createElement("canvas").getContext("2d")!;
                ctx.font = getComputedStyle(el).font;
                return Math.max(...[...el.options].map((o) => ctx.measureText(o.text).width)) + 32 > el.getBoundingClientRect().width;
              })
              .map((el) => el.getAttribute("aria-label")),
          };
        });
        assert.deepEqual(layout, { overflow: false, outside: [], clipped: [] }, `${name}/${theme}/${width}: ${JSON.stringify(layout)}`);
        await page.locator(".pg-properties").evaluate((el) => {
          el.closest(".pg-tab-panel")!.scrollTop = 0;
        });
        await page.locator(".pg-inspector").screenshot({ path: `out/feature-panel/${name}-${theme}-${width}.png` });
      }
    }
  }
  assert.deepEqual(errors, []);
});
