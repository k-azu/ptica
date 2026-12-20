// Turns the results of the tools into MCP responses. The evaluation starts the same stdio server that ships, so it
// receives the same text.
import type { ToolErrorBody } from "@ptica/host-tools";

/** A slide that render_slide drew: its image, its ID and issues, and for one slide, the version and the proposal. */
type RenderedSlide = { slideId: string; mimeType: string; data: string } & Record<string, unknown>;
export type McpContent =
  | { type: "text"; text: string }
  | {
      type: "image";
      mimeType: string;
      data: string;
    };
export type McpToolResult = { content: McpContent[]; isError?: boolean };

export function toolContent(name: string, value: unknown): McpToolResult {
  if (name === "render_slide") return renderContent(value as Record<string, unknown>);
  return { content: [{ type: "text", text: JSON.stringify(value) }] };
}

export function errorContent(body: ToolErrorBody): McpToolResult {
  return { isError: true, content: [{ type: "text", text: JSON.stringify(body) }] };
}

/**
 * The text of render_slide is its result without the images, in the same order. Each image follows the text of its
 * slide, which names the slide and its issues, so that the agent can tell the images apart.
 */
function renderContent(value: Record<string, unknown>): McpToolResult {
  if (!Array.isArray(value.slides)) return { content: slideContent(value as RenderedSlide) };
  const { slides, ...head } = value as { slides: RenderedSlide[] };
  return {
    content: [{ type: "text", text: JSON.stringify({ ...head, slideIds: slides.map((s) => s.slideId) }) }, ...slides.flatMap(slideContent)],
  };
}

function slideContent({ mimeType, data, ...text }: RenderedSlide): McpContent[] {
  return [
    { type: "text", text: JSON.stringify(text) },
    { type: "image", mimeType, data },
  ];
}
