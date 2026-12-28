// Open XML SDK（tools/ooxml-validate）で出力をスキーマに照らして検証する。
// 外部検証グループのglobalSetupで、指定SDKと検証器の起動を必須にする。
import { spawnSync } from "node:child_process";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { addSection, insertConnectorDetour, insertConnectorSegmentDetour, PRESET_NAMES, shapeAdjustmentValues } from "@ptica/core/engine";
import { type ChartElement, createChart, isChartElement } from "@ptica/extension-chart";
import { getTextBody } from "@ptica/extension-office/app-api";
import {
  addConnector,
  createEmptyDeck,
  createFrame,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  Editor,
  setHeaderFooter,
  setPageNumbering,
  TEXT_VERTICAL_MODES,
} from "@ptica/extension-office/model";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { afterAll, beforeAll, describe, expect, it } from "vitest";
import { curvesDeck } from "../../../tests/fixtures/curves-deck.ts";
import { groupEditsDeck } from "../../../tests/fixtures/group-edits-deck.ts";
import { exportPptx } from "../../../tests/fixtures/office-sdk.ts";
import { authoringDeck, authoringImages } from "../examples/authoring-deck.ts";
import { bulletDeck } from "../examples/bullet-deck.ts";
import { chartDeck } from "../examples/chart-deck.ts";
import { chartKindsDeck } from "../examples/chart-kinds-deck.ts";
import { fillDeck } from "../examples/fill-deck.ts";
import { gradientDeck } from "../examples/gradient-deck.ts";
import { masterDeck } from "../examples/master-deck.ts";
import { deck, images } from "../examples/sample-deck.ts";
import { tableDeck } from "../examples/table-deck.ts";

const symbolBulletDeck = bulletDeck();
getTextBody(symbolBulletDeck, "t").paragraphs[5]!.bullet = {
  kind: "char",
  char: "\uf06c",
  font: { kind: "name", value: "Wingdings" },
  size: 100000,
};
const project = new URL("../../../tools/ooxml-validate", import.meta.url).pathname;
const autofitDeck = createEmptyDeck();
autofitDeck.slides.push(
  createSlide("autofit", [
    createTextBox(
      "resize",
      createFrame(0, 0, 1000000, 1000000),
      createTextBody([], { autofit: { kind: "resizeShape" }, wrap: false, paragraphSpacingAtEdges: true }),
    ),
    createTextBox(
      "shrink",
      createFrame(1000000, 0, 1000000, 1000000),
      createTextBody([], { autofit: { kind: "shrinkText", fontScale: 45000 }, paragraphSpacingAtEdges: false }),
    ),
  ]),
);

const effectsDeck = structuredClone(deck);
effectsDeck.strictFirstAndLastChars = false;
for (const slide of effectsDeck.slides)
  for (const el of slide.elements) {
    if (el.type === "shape" || el.type === "image")
      el.shadow = {
        color: { kind: "rgb", value: "333333", alpha: 65000 },
        blurRadius: 292100,
        distance: 139700,
        angle: 2700000,
        rotateWithShape: false,
      };
    if (el.type === "image") el.crop = { left: 0, right: 0, top: -210, bottom: 89621 };
    if (el.type === "shape" && el.text)
      for (const p of el.text.paragraphs) {
        p.latinLineBreak = true;
        p.fontAlign = "middle";
        for (const r of p.inlines) r.style.kerning = 0;
      }
  }

const placeholderDeck = createEmptyDeck();
const roleText = (id: string, role: "title" | "subtitle" | "body", y: number) =>
  createTextBox(id, createFrame(914400, y, 9144000, 914400), createTextBody([]), { role });
placeholderDeck.slides.push(
  createSlide("cover", [roleText("title", "title", 914400), roleText("subtitle", "subtitle", 2286000)]),
  createSlide("content", [roleText("title-2", "title", 457200), roleText("body-1", "body", 1828800), roleText("body-2", "body", 3200400)]),
  createSlide("heading", [roleText("title-3", "title", 457200)]),
);

const numbered = new Editor(placeholderDeck);
numbered.transact({ operations: setPageNumbering(numbered.deck, { enabled: true, start: 0, hideFirst: true }) });
const numbers = numbered.deck;
numbered.transact({ operations: setPageNumbering(numbered.deck, { enabled: false }) });

const sectioned = new Editor(numbers);
sectioned.transact({ operations: addSection(sectioned.deck, "section", "本編", "content") });

const emptySection = new Editor(sectioned.deck);
emptySection.transact({ operations: addSection(emptySection.deck, "first", "表紙", "cover") });

const notesDefault = structuredClone(placeholderDeck);
notesDefault.slides[0]!.notes = "発表者ノート & <説明>\n日本語 😀";
const notesMasters = structuredClone(masterDeck());
notesMasters.slides[0]!.notes = notesDefault.slides[0]!.notes;
const notesMixed = structuredClone(notesMasters);
notesMixed.slides.push(createSlide("plain"));
notesMixed.slides[2]!.notes = "既定のマスターと独自のマスターを混在";
notesMixed.masters![0]!.theme = structuredClone(notesMixed.theme);

const partialPresets = createEmptyDeck();
partialPresets.slides.push(
  createSlide(
    "presets",
    PRESET_NAMES.map((name, index) => {
      const shape = createShape(`shape-${index}`, name, createFrame(0, 0, 2000000, 1000000));
      const last = Object.entries(shapeAdjustmentValues(shape)).at(-1);
      if (last) shape.adjustments = { [last[0]]: last[1] };
      return shape;
    }),
  ),
);

const detourDeck = createEmptyDeck();
const detourShape = createShape("c", "bentConnector3", createFrame(2000000, 1000000, 0, 3000000));
detourDeck.slides.push(createSlide("s", [detourShape]));
const detourEditor = new Editor(detourDeck);
if (!detourEditor.transact({ operations: insertConnectorDetour(detourShape, 0, { x: 1000000, y: 1500000 }) }).ok)
  throw new Error("検証用の迂回経路を作成できません");

const autoDeck = createEmptyDeck();
autoDeck.slides.push(
  createSlide("s", [
    createShape("a", "rect", createFrame(4000000, 0, 1000000, 1000000)),
    createShape("b", "rect", createFrame(0, 0, 1000000, 1000000)),
  ]),
);
const autoEditor = new Editor(autoDeck);
if (!autoEditor.transact({ operations: addConnector(autoDeck, "c", "a", "b", "auto", { startSide: "right", endSide: "left" }) }).ok)
  throw new Error("検証用の自動折れ線を作成できません");
const attachedDetour = new Editor(autoEditor.deck);
const attachedLine = attachedDetour.deck.slides[0]!.elements[2];
if (
  attachedLine?.type !== "shape" ||
  !attachedDetour.transact({ operations: insertConnectorSegmentDetour(attachedLine, 0, { x: -400000, y: -400000 }) }).ok
)
  throw new Error("検証用の接続済み迂回経路を作成できません");

const explicitGrouping = createEmptyDeck();
for (const kind of ["bar", "line", "area"] as const)
  explicitGrouping.slides.push(
    createSlide(`clustered-${kind}`, [
      createChart(`c-${kind}`, createFrame(0, 0, 6000000, 4000000), {
        kind,
        title: "並べる",
        grouping: "clustered",
        categories: ["A", "B"],
        series: [
          { name: "第1", values: [1, 2], color: { kind: "rgb", value: "FF0000" } },
          { name: "第2", values: [100, 200], color: { kind: "rgb", value: "0000FF" }, secondaryAxis: true },
        ],
        ...(kind === "bar" ? { direction: "horizontal" as const } : {}),
      }),
    ]),
  );

const cellTextDeck = createEmptyDeck();
const cellTextTable = createTable("t", createFrame(0, 0, 7000000, 1000000), 1, TEXT_VERTICAL_MODES.length);
for (const [i, vertical] of TEXT_VERTICAL_MODES.entries())
  Object.assign(cellTextTable.cells[i]!.text, { vertical, insets: { left: 180000, top: 0, right: 36000, bottom: 108000 } });
cellTextDeck.slides.push(createSlide("s", [cellTextTable]));

const footerOnMaster = new Editor(masterDeck());
const seriesLabelsDeck = structuredClone(chartDeck());
for (const slide of seriesLabelsDeck.slides) {
  const element = slide.elements.find((element) => isChartElement(element)) as ChartElement | undefined;
  if (!element) continue;
  const chart = element.data;
  chart.dataLabels = { value: true, category: false, percent: false };
  chart.series[0]!.dataLabels = { value: true, category: true, percent: false, seriesName: true, legendKey: true, separator: "|" };
  if (chart.series[1]) chart.series[1].dataLabels = null;
}
footerOnMaster.transact({
  operations: setHeaderFooter(footerOnMaster.deck, {
    footer: { enabled: true, text: "社外秘" },
    date: { enabled: true, mode: "fixed", text: "2026年11月" },
  }),
});

interface FileResult {
  file: string;
  errors: { id: string; description: string; part: string | null; path: string | null }[];
}

describe("Open XML SDK validation", () => {
  const dir = mkdtempSync(join(tmpdir(), "ptica-"));
  afterAll(() => rmSync(dir, { recursive: true, force: true }));

  const examples = [
    ["サンプル", deck],
    ["外側の影・画像外トリミング・欧文改行", effectsDeck],
    ["線形グラデーション", gradientDeck()],
    ["色変換・円形グラデーション・柄", fillDeck()],
    ["箇条書きとタブ", bulletDeck()],
    ["Wingdingsの大きい黒丸", symbolBulletDeck],
    ["独自マスターとレイアウト", masterDeck()],
    ["既定マスターとノート", notesDefault],
    ["複数マスターとノート", notesMasters],
    ["既定・独自マスターの混在とノート", notesMixed],
    ["結合表", tableDeck()],
    ["insets and directions of text in cells", cellTextDeck],
    ["groups changed inside and as one", groupEditsDeck()],
    ["グラフと折れ線", chartDeck()],
    ["系列別ラベルと非表示の上書き", seriesLabelsDeck],
    ["複合・横棒・積み上げ・面・ドーナツ・レーダー・散布図", chartKindsDeck()],
    ["明示した並列グラフと横棒の第2軸", explicitGrouping],
    ["データラベル・軸・凡例・画像の塗り・切り抜き・SVG・非表示・フッター", authoringDeck()],
    ["独自マスターの入力枠のないフッター", footerOnMaster.deck],
    ["テキストの自動調整と段落端余白", autofitDeck],
    ["プレースホルダー", placeholderDeck],
    ["ページ番号", numbers],
    ["セクション", sectioned.deck],
    ["空のセクション", emptySection.deck],
    ["ページ番号無効", numbered.deck],
    ["全プリセットの調整値補完", partialPresets],
    ["編集ハンドルのある迂回経路", detourEditor.deck],
    ["両端が同じ高さの自動コネクタ", autoEditor.deck],
    ["標準カギ線と継ぎ目の接続点で表した迂回経路", attachedDetour.deck],
    ["automatic curves and curves bent by hand", curvesDeck()],
  ] as const;
  const validations = new Map<string, FileResult>();
  // SDKの起動・スキーマ初期化をバージョン単位で共有し、ケースごとの判定は残す。
  beforeAll(async () => {
    for (const version of ["Office2007", "Office2010"] as const) {
      const files = new Map<string, string>();
      for (const [index, [name, source]] of examples.entries()) {
        if ((name.includes("セクション") ? "Office2010" : "Office2007") !== version) continue;
        const file = join(dir, `sample-${index}.pptx`);
        writeFileSync(file, (await exportPptx(source, { resolveAsset: (asset) => authoringImages[asset.id] ?? images[asset.id]! })).data);
        files.set(file, name);
      }
      const result = spawnSync(
        "dotnet",
        ["run", "--no-build", "--project", project, "--", "--json", "--version", version, ...files.keys()],
        {
          encoding: "utf8",
          timeout: 180_000,
          maxBuffer: 16 * 1024 * 1024,
        },
      );
      expect(result.error, result.stderr).toBeUndefined();
      expect([0, 1], result.stderr).toContain(result.status);
      const results = JSON.parse(result.stdout) as FileResult[];
      // 欠落・重複・別ファイルの結果を成功として扱わない。
      expect(results.map((value) => value.file).sort()).toEqual([...files.keys()].sort());
      expect(result.status).toBe(results.some((value) => value.errors.length > 0) ? 1 : 0);
      for (const value of results) validations.set(files.get(value.file)!, value);
    }
  }, 180_000);
  it.each(examples)("%sにOpen XML SDKのスキーマエラーがない", (name) => {
    expect(validations.get(name)).toBeDefined();
    expect(validations.get(name)!.errors).toEqual([]);
  });

  const invalidValidations = new Map<string, FileResult>();
  beforeAll(async () => {
    const invalidFiles = new Map<string, string>();
    for (const kind of ["master", "layout"]) {
      const parts = unzipSync((await exportPptx(notesMixed)).data);
      const layoutPath = "ppt/slideMasters/slideMaster1.xml";
      const layoutId = strFromU8(parts[layoutPath]!).match(/<p:sldLayoutId id="(\d+)"/)![1]!;
      const target = kind === "master" ? "ppt/presentation.xml" : "ppt/slideMasters/slideMaster2.xml";
      const pattern = kind === "master" ? /(<p:sldMasterId id=")[0-9]+/ : /(<p:sldLayoutId id=")[0-9]+/;
      parts[target] = strToU8(strFromU8(parts[target]!).replace(pattern, (_, prefix) => `${prefix}${layoutId}`));
      const file = join(dir, `duplicate-${kind}-id.pptx`);
      writeFileSync(file, zipSync(parts));
      invalidFiles.set(kind, file);
    }
    for (const part of ["notesMasters/notesMaster1", "slideMasters/slideMaster2"]) {
      const parts = unzipSync((await exportPptx(notesMixed)).data);
      const [folder, name] = part.split("/");
      const path = `ppt/${folder}/_rels/${name}.xml.rels`;
      parts[path] = strToU8(strFromU8(parts[path]!).replace(/Target="\.\.\/theme\/theme\d+\.xml"/, 'Target="../theme/theme1.xml"'));
      const file = join(dir, `shared-theme-${name}.pptx`);
      writeFileSync(file, zipSync(parts));
      invalidFiles.set(part, file);
    }
    // 起動を共有しても、各異常ファイルの前後の正常ファイルと処理継続を検証する。
    const files = [...invalidFiles.values()].flatMap((file) => [validations.get("サンプル")!.file, file, validations.get("結合表")!.file]);
    const result = spawnSync("dotnet", ["run", "--no-build", "--project", project, "--", "--json", ...files], {
      encoding: "utf8",
      timeout: 180_000,
      maxBuffer: 16 * 1024 * 1024,
    });
    expect(result.error, result.stderr).toBeUndefined();
    expect(result.status, result.stderr).toBe(1);
    const results = JSON.parse(result.stdout) as FileResult[];
    expect(results.map((value) => value.file)).toEqual(files);
    for (const [index, key] of [...invalidFiles.keys()].entries()) {
      expect(results[index * 3]!.errors).toEqual([]);
      expect(results[index * 3 + 2]!.errors).toEqual([]);
      invalidValidations.set(key, results[index * 3 + 1]!);
    }
  }, 180_000);

  it.each(["master", "layout"])(
    "%s と別のマスターのレイアウトのIDが重複すると互換性エラーにする",
    (kind) => {
      expect(invalidValidations.get(kind)).toBeDefined();
      expect(invalidValidations.get(kind)!.errors.map((error) => error.id)).toEqual(["DuplicateMasterLayoutId"]);
    },
    180_000,
  );

  it.each(["notesMasters/notesMaster1", "slideMasters/slideMaster2"])(
    "%s が他のマスターのテーマを共有すると互換性エラーにする",
    (part) => {
      expect(invalidValidations.get(part)).toBeDefined();
      expect(invalidValidations.get(part)!.errors.map((error) => error.id)).toEqual(["SharedMasterTheme"]);
    },
    180_000,
  );
});
