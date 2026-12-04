import assert from "node:assert/strict";
import { loadDocument } from "@ptica/extension-office/document";
import type { Deck, Slide } from "@ptica/extension-office/model";
import { exportPptx } from "@ptica/extension-office/pptx";
import { strFromU8, unzipSync } from "fflate";
import type { Browser, Frame } from "playwright";
import * as vscode from "vscode";
import { images as sampleImages } from "../../../packages/ooxml/examples/sample-deck.ts";
import { bridgeRequest } from "../src/bridge.ts";
import { decodeProject, projectImages } from "../src/project.ts";
import { ToolError } from "../src/tool-error.ts";
import { createJsonDocument, testApi } from "./scenario-document.ts";

export async function checkImages(root: vscode.Uri, browser: Browser): Promise<void> {
  const source = vscode.Uri.joinPath(root, "mcp-source.png");
  const bytes = sampleImages.gradient!;
  await vscode.workspace.fs.writeFile(source, bytes);
  await vscode.workspace.fs.writeFile(vscode.Uri.joinPath(root, "broken.png"), new Uint8Array([1, 2, 3]));
  const definitions = (await bridgeRequest(root.fsPath, "/tools")) as { tools: { name: string }[] };
  assert.ok(definitions.tools.some((tool) => tool.name === "propose_image"));
  for (const suffix of ["ptica.json", "ptica"]) {
    const path = `slides/MCP画像.${suffix}`;
    let created: { document: string };
    if (suffix === "ptica")
      created = (await bridgeRequest(root.fsPath, "/call", { name: "create_document", arguments: { path } })) as { document: string };
    else {
      const json = vscode.Uri.joinPath(root, path);
      await createJsonDocument(json);
      created = { document: json.toString() };
    }
    const uri = vscode.Uri.parse(created.document);
    const call = (name: string, input: Record<string, unknown> = {}) =>
      bridgeRequest(root.fsPath, "/call", { name, arguments: { document: created.document, ...input } });
    const read = async (proposalId?: string) =>
      (await call("read_deck", { includeModel: true, slideId: "slide-1", ...(proposalId ? { proposalId } : {}) })) as {
        version: number;
        slide: Slide;
      };
    const initial = await read();
    const disk = await vscode.workspace.fs.readFile(uri);
    const files = async () => {
      try {
        return (await vscode.workspace.fs.readDirectory(vscode.Uri.joinPath(root, "slides/assets"))).map(([name]) => name).sort();
      } catch {
        return [];
      }
    };
    const originalFiles = await files();
    const input = {
      baseVersion: initial.version,
      slideId: "slide-1",
      path: "mcp-source.png",
      id: "mcp-picture",
      frame: { x: 50, y: 50, width: 200, height: 100 },
      mode: "cover",
    };
    await assert.rejects(() => call("propose_image", { ...input, path: "broken.png" }), /PNG, JPEG, (?:GIF, or SVG|or GIF)/);
    assert.deepEqual(await read(), initial);
    const proposal = (await call("propose_image", input)) as { proposalId: string; assetId: string };
    const preview = await read(proposal.proposalId);
    const picture = preview.slide.elements.find((el) => el.id === "mcp-picture")!;
    assert.equal(picture.type, "image");
    assert.equal(picture.frame.x, 50 * 12700);
    assert.equal(picture.frame.cx, 200 * 12700);
    assert.deepEqual((await read()).slide, initial.slide);
    assert.deepEqual(await vscode.workspace.fs.readFile(uri), disk);
    assert.deepEqual(await files(), originalFiles, "提案時に画像ファイルを書かない");
    const png = (await call("render_slide", { slideId: "slide-1", proposalId: proposal.proposalId, width: 640 })) as { mimeType: string };
    assert.equal(png.mimeType, "image/png");
    // 全スライドを同じ版でまとめて描画・検査し、版が違えば描画しない。
    const batch = (await call("render_slide", { proposalId: proposal.proposalId, width: 320 })) as {
      version: number;
      slides: { slideId: string; mimeType: string }[];
    };
    assert.equal(batch.version, initial.version);
    assert.deepEqual(
      batch.slides.map((s) => [s.slideId, s.mimeType]),
      [["slide-1", "image/png"]],
    );
    const inspected = (await call("inspect_slide", { slideIds: ["slide-1"], version: initial.version })) as {
      version: number;
      slides: { slideId: string; issues: unknown[] }[];
    };
    assert.deepEqual(
      inspected.slides.map((s) => s.slideId),
      ["slide-1"],
    );
    await assert.rejects(
      () => call("inspect_slide", { version: initial.version + 100 }),
      (error: unknown) => error instanceof ToolError && error.body.code === "stale-version",
    );
    await call("open_document");
    let frame: Frame | undefined;
    for (let attempt = 0; attempt < 60 && !frame; attempt++) {
      for (const context of browser.contexts())
        for (const page of context.pages())
          for (const candidate of page.frames())
            if (
              (await candidate
                .locator(".pg-document-title")
                .filter({ hasText: "MCP画像" })
                .count()
                .catch(() => 0)) &&
              (await candidate
                .frameElement()
                .then((element) => element.isVisible())
                .catch(() => false))
            )
              frame = candidate;
      if (!frame) await new Promise((resolve) => setTimeout(resolve, 100));
    }
    assert.ok(frame);
    await frame.locator("#proposal img").first().waitFor({ state: "visible" });
    assert.ok(
      await frame
        .locator("#proposal img")
        .first()
        .evaluate((el: HTMLImageElement) => el.complete && el.naturalWidth > 0),
    );
    await frame.getByRole("button", { name: "提案を破棄", exact: true }).click();
    assert.deepEqual((await read()).slide, initial.slide);
    assert.deepEqual(await files(), originalFiles);

    const note = (await call("propose_edits", {
      baseVersion: initial.version,
      label: "既存の提案",
      edits: [{ type: "setSlideProps", slideId: "slide-1", props: { notes: "保持する" } }],
    })) as { proposalId: string };
    const added = (await call("propose_image", { ...input, proposalId: note.proposalId })) as { proposalId: string; assetId: string };
    assert.equal((await read(added.proposalId)).slide.notes, "保持する");
    const revised = (await call("propose_edits", {
      baseVersion: initial.version,
      proposalId: added.proposalId,
      label: "画像の位置を調整",
      edits: [{ type: "moveBy", elementIds: ["mcp-picture"], dxPt: 1, dyPt: 0 }],
    })) as { proposalId: string };
    await vscode.commands.executeCommand("ptica.acceptProposal", revised.proposalId);
    const accepted = (await read()).slide;
    assert.equal(accepted.elements.find((el) => el.id === "mcp-picture")!.frame.x, 51 * 12700);
    assert.equal(accepted.notes, "保持する");
    await vscode.commands.executeCommand("undo");
    assert.deepEqual((await read()).slide, initial.slide);
    await vscode.commands.executeCommand("redo");
    assert.deepEqual((await read()).slide, accepted);
    // 直前のRedoの同期で編集画面の文書が置き換わると、画像の読み込み中の貼り付けは中断される（文書の取り違えを防ぐ）。
    // 利用者と同じく、中断の通知が出たら貼り付け直す。
    for (let attempt = 0; attempt < 3; attempt++) {
      await frame.evaluate(
        (data) => {
          document.querySelector(".pg-status")!.textContent = "";
          const canvas = document.querySelector<HTMLElement>(".pg-canvas")!;
          canvas.focus();
          const clipboard = new DataTransfer();
          clipboard.items.add(new File([new Uint8Array(data)], "clipboard.png", { type: "image/png" }));
          canvas.dispatchEvent(new ClipboardEvent("paste", { bubbles: true, cancelable: true, clipboardData: clipboard }));
        },
        [...bytes],
      );
      for (let i = 0; i < 50 && (await read()).slide.elements.filter((el) => el.type === "image").length < 2; i++) {
        if ((await frame.locator(".pg-status").textContent())?.includes("読み込み中に文書が切り替わりました")) break;
        await new Promise((resolve) => setTimeout(resolve, 50));
      }
      if ((await read()).slide.elements.filter((el) => el.type === "image").length >= 2) break;
    }
    const pasted = (await read()).slide;
    assert.equal(pasted.elements.filter((el) => el.type === "image").length, 2, `${suffix}: ${await frame.locator("#app").innerText()}`);
    await vscode.commands.executeCommand("undo");
    assert.deepEqual((await read()).slide, accepted);
    await vscode.commands.executeCommand("redo");
    assert.deepEqual((await read()).slide, pasted);
    await vscode.commands.executeCommand("undo");
    assert.deepEqual((await read()).slide, accepted);
    // An edit from the view that fails, here for an image without its data, keeps the images of the document, which
    // its versions share, also one that the edit sent again.
    const api = await testApi();
    const view = (await api.viewRequest(uri, "state", undefined)) as { version: number; deck: Deck };
    const asset = view.deck.assets.find((candidate) => accepted.elements.some((el) => el.type === "image" && el.assetId === candidate.id))!;
    await assert.rejects(
      () =>
        api.viewRequest(uri, "transact", {
          baseVersion: view.version,
          operations: [{ type: "insertAsset", index: view.deck.assets.length, asset: { ...asset, id: "image-without-data" } }],
          images: { [asset.id]: [...bytes] },
        }),
      /Image data not found: image-without-data/,
    );
    const later = decodeProject(api.document(uri)!.text);
    later.slides[0]!.notes = "After a failed edit";
    api.replaceDocument(uri, later);
    assert.equal((await read()).slide.notes, "After a failed edit", "a later edit still has the image of the document");
    await vscode.commands.executeCommand("undo");
    assert.deepEqual((await read()).slide, accepted);
    // An image whose asset ID names a member of objects is added like any other.
    const current = (await api.viewRequest(uri, "state", undefined)) as { version: number; deck: Deck };
    await api.viewRequest(uri, "transact", {
      baseVersion: current.version,
      operations: [{ type: "insertAsset", index: current.deck.assets.length, asset: { ...asset, id: "constructor" } }],
      images: { constructor: [...bytes] },
    });
    await vscode.commands.executeCommand("undo");
    assert.deepEqual((await read()).slide, accepted);
    const svg =
      '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 40 20"><defs><linearGradient id="g"><stop stop-color="red"/></linearGradient></defs><path style="fill:url(\'#g\')" d="M0 0h40v20H0z"/></svg>';
    await vscode.workspace.fs.writeFile(vscode.Uri.joinPath(root, "drawing.svg"), Buffer.from(svg));
    const version = (await read()).version;
    const inline = { type: "addContent", slideId: "slide-1", content: { type: "svg", id: "inline", width: 80, svg, alt: "赤い長方形" } };
    const file = { type: "addContent", slideId: "slide-1", content: { type: "image", id: "file", width: 80, path: "drawing.svg" } };
    const unsafe = svg.replace("<path", '<path onclick="run()"');
    await assert.rejects(
      () =>
        call("propose_edits", {
          baseVersion: version,
          label: "SVGの検証",
          edits: [{ ...inline, content: { ...inline.content, svg: unsafe } }],
        }),
      /SVG must omit event handlers/,
    );
    const standalone = (await call("propose_image", {
      ...input,
      baseVersion: version,
      path: "drawing.svg",
      id: "cropped-svg",
      crop: { x: 0, y: 0, width: 20, height: 20 },
    })) as { proposalId: string };
    const cropped = (await read(standalone.proposalId)).slide.elements.find((el) => el.id === "cropped-svg");
    assert.ok(cropped?.type === "image" && cropped.vectorAssetId);
    assert.equal(cropped.crop.right, 50000);
    await frame.getByRole("button", { name: "提案を破棄", exact: true }).click();
    const svgProposal = (await call("propose_edits", { baseVersion: version, label: "SVGの挿入", edits: [inline, file] })) as {
      proposalId: string;
    };
    await vscode.commands.executeCommand("ptica.acceptProposal", svgProposal.proposalId);
    const withSvg = (await read()).slide;
    await vscode.commands.executeCommand("workbench.action.files.save");
    const saved = await vscode.workspace.fs.readFile(uri);
    let deck: Deck, images: Record<string, Uint8Array>;
    if (suffix === "ptica") {
      ({ deck, images } = loadDocument(saved));
      assert.deepEqual(await files(), originalFiles);
    } else {
      const text = Buffer.from(saved).toString("utf8");
      deck = decodeProject(text);
      images = {};
      for (const [id, file] of Object.entries(projectImages(text)))
        images[id] = await vscode.workspace.fs.readFile(vscode.Uri.joinPath(uri, "..", file));
    }
    assert.deepEqual(Buffer.from(images[added.assetId]!), Buffer.from(bytes));
    for (const id of ["inline", "file"]) {
      const element = deck.slides[0]!.elements.find((el) => el.id === id);
      assert.ok(element?.type === "image" && element.vectorAssetId);
      if (id === "inline") assert.equal(element.description, "赤い長方形");
      assert.equal(Buffer.from(images[element.vectorAssetId]!).toString(), svg);
      assert.deepEqual([...images[element.assetId]!.slice(0, 8)], [137, 80, 78, 71, 13, 10, 26, 10]);
    }
    const exported = exportPptx(deck, { resolveAsset: (asset) => images[asset.id]! });
    assert.equal(exported.diagnostics.filter((d) => d.severity === "error").length, 0);
    const parts = unzipSync(exported.data);
    assert.match(strFromU8(parts["ppt/slides/slide1.xml"]!), /svgBlip/u);
    assert.ok(Object.entries(parts).some(([name, data]) => name.startsWith("ppt/media/") && strFromU8(data) === svg));
    await vscode.workspace.fs.writeFile(vscode.Uri.joinPath(root, `mcp-image-${suffix}.pptx`), exported.data);
    await vscode.commands.executeCommand("workbench.action.closeActiveEditor");
    await call("open_document");
    assert.deepEqual((await read()).slide, withSvg);
    await vscode.commands.executeCommand("workbench.action.closeActiveEditor");
  }
  console.log("VSCode実機: MCP画像の提案・破棄・部分修正・PNG確認・承認・Undo/Redo・両文書形式の保存再読込・PPTXが合格");
}
