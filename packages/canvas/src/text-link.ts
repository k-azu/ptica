// The links in the text of a slide that is drawn.
import type { TextLink } from "@ptica/core/app-api";

const SCHEMES = new Set(["http:", "https:", "mailto:"]);

/** Whether a link to the URL may open. Documents come from others, whose links must not run a script or open a file. */
export const isOpenableUrl = (url: string): boolean => URL.canParse(url) && SCHEMES.has(new URL(url).protocol);

/** Opens a URL beside the page. Returns false for one that must not open. */
export function openUrl(url: string, view: Window): boolean {
  if (!isOpenableUrl(url)) return false;
  view.open(url, "_blank", "noopener,noreferrer");
  return true;
}

/** The link that a node of a drawn slide belongs to. */
export function drawnLink(target: EventTarget | null): TextLink | undefined {
  const { href, slideLink } = (target as Element | null)?.closest?.<HTMLElement>("[data-href], [data-slide-link]")?.dataset ?? {};
  return href !== undefined ? { url: href } : slideLink !== undefined ? { slideId: slideLink } : undefined;
}
