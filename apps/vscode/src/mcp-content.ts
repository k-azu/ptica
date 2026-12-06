// ツールの結果をMCPの応答へ変換する。配布するstdioサーバーと評価のMCPサーバーが同じ変換を使う。
import type { ToolErrorBody } from "@ptica/host-tools";

type RenderedSlide = { slideId: string; mimeType: string; data: string; issues?: unknown[] };
type RenderResult = (RenderedSlide | { slides: RenderedSlide[] }) & {
  version: number;
  latestVersion?: number;
  proposalId?: string;
  status?: string;
  followedFrom?: string;
  nextBaseVersion?: number;
};
export type McpContent =
  | { type: "text"; text: string }
  | {
      type: "image";
      mimeType: string;
      data: string;
    };
export type McpToolResult = { content: McpContent[]; isError?: boolean };

export function toolContent(name: string, value: unknown): McpToolResult {
  if (name === "render_slide") return renderContent(value as RenderResult);
  return { content: [{ type: "text", text: JSON.stringify(value) }] };
}

export function errorContent(body: ToolErrorBody): McpToolResult {
  return { isError: true, content: [{ type: "text", text: JSON.stringify(body) }] };
}

/** 複数枚では、各画像の直前にスライドIDと検査結果の文字を置いて対応を示す。 */
function renderContent(value: RenderResult): McpToolResult {
  const { version, latestVersion, proposalId, status, followedFrom, nextBaseVersion } = value;
  const meta = {
    version,
    ...(latestVersion !== undefined ? { latestVersion } : {}),
    ...(proposalId ? { proposalId } : {}),
    ...(status ? { status } : {}),
    ...(followedFrom ? { followedFrom } : {}),
    ...(nextBaseVersion !== undefined ? { nextBaseVersion } : {}),
  };
  const issues = (s: RenderedSlide) => (s.issues ? { issues: s.issues } : {});
  if (!("slides" in value))
    return {
      content: [
        { type: "text", text: JSON.stringify({ ...meta, slideId: value.slideId, ...issues(value) }) },
        { type: "image", mimeType: value.mimeType, data: value.data },
      ],
    };
  return {
    content: [
      { type: "text", text: JSON.stringify({ ...meta, slideIds: value.slides.map((s) => s.slideId) }) },
      ...value.slides.flatMap((s): McpContent[] => [
        { type: "text", text: JSON.stringify({ slideId: s.slideId, ...issues(s) }) },
        { type: "image", mimeType: s.mimeType, data: s.data },
      ]),
    ],
  };
}
