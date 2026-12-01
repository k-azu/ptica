import { mkdtemp, open, rm, symlink, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { createEmptyDeck, points } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { imageProposalFrame, imageProposalInput } from "./image-proposal.ts";
import { readWorkspaceImage } from "./image-source.ts";

it("画像はワークスペース内の通常ファイルから読み、外部リンク・空・過大ファイルを拒否する", async () => {
  const root = await mkdtemp(join(tmpdir(), "cupptx-images-"));
  const outside = await mkdtemp(join(tmpdir(), "cupptx-images-outside-"));
  try {
    const bytes = new Uint8Array([1, 2, 3]);
    await writeFile(join(root, "画像.png"), bytes);
    expect(await readWorkspaceImage(root, "画像.png")).toEqual(bytes);
    expect(await readWorkspaceImage(root, join(root, "画像.png"))).toEqual(bytes);
    await writeFile(join(outside, "image.png"), bytes);
    await expect(readWorkspaceImage(root, join(outside, "image.png"))).rejects.toThrow("inside the workspace");
    await symlink(join(outside, "image.png"), join(root, "link.png"));
    await expect(readWorkspaceImage(root, "link.png")).rejects.toThrow("inside the workspace");
    await expect(readWorkspaceImage(root, ".")).rejects.toThrow("regular image file");
    await writeFile(join(root, "empty.png"), "");
    await expect(readWorkspaceImage(root, "empty.png")).rejects.toThrow("20 MiB");
    const large = await open(join(root, "large.png"), "w");
    await large.truncate(20 * 1024 * 1024 + 1);
    await large.close();
    await expect(readWorkspaceImage(root, "large.png")).rejects.toThrow("20 MiB");
    // 誤りの種類を返し、AIが画像の指定を直すべきだと分かるようにする。
    for (const path of ["large.png", "missing.png", "link.png", join(outside, "image.png")])
      await expect(readWorkspaceImage(root, path)).rejects.toMatchObject({ body: { code: "invalid-image" } });
  } finally {
    await rm(root, { recursive: true, force: true });
    await rm(outside, { recursive: true, force: true });
  }
});

it("pt指定と縦横比を保つ既定配置を使い、不正なMCP引数を拒否する", () => {
  const input = { baseVersion: 0, slideId: "s", path: "image.png" };
  expect(imageProposalInput(input)).toEqual(input);
  const cropped = { ...input, crop: { x: 10, y: 20, width: 300, height: 100 } };
  expect(imageProposalInput(cropped)).toEqual(cropped);
  for (const extra of [
    { baseVersion: -1 },
    { path: "" },
    { id: "bad id" },
    { mode: "stretch" },
    { label: 1 },
    { unknown: true },
    { frame: { x: 0, y: 0, width: 0, height: 10 } },
    { frame: { x: 0, y: 0, width: 10, height: NaN } },
    { frame: { x: 0, y: 0, width: 10, height: 10, bogus: 0 } },
    { crop: { x: -1, y: 0, width: 10, height: 10 } },
    { crop: { x: 0, y: 0, width: 0, height: 10 } },
    { crop: { x: 0, y: 0, width: 10 } },
  ])
    expect(() => imageProposalInput({ ...input, ...extra })).toThrow();
  const deck = createEmptyDeck();
  const image = { pixelWidth: 800, pixelHeight: 400 };
  const auto = imageProposalFrame(deck, image);
  expect(auto.cx / auto.cy).toBeCloseTo(2);
  expect(auto.x * 2 + auto.cx).toBeCloseTo(deck.slideSize.cx, -1);
  expect(imageProposalFrame(deck, image, { x: 24, y: 48, width: 200, height: 100 })).toMatchObject({
    x: points(24),
    y: points(48),
    cx: points(200),
    cy: points(100),
  });
});
