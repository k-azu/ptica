import { SaxesParser } from "saxes";

export const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

export const NS = {
  a: "http://schemas.openxmlformats.org/drawingml/2006/main",
  r: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
  p: "http://schemas.openxmlformats.org/presentationml/2006/main",
} as const;

/** `xmlns:a` `xmlns:r` `xmlns:p` をまとめて宣言する。 */
export const PML_NS = `xmlns:a="${NS.a}" xmlns:r="${NS.r}" xmlns:p="${NS.p}"`;

export function escapeText(s: string): string {
  return s.replace(/[&<>]/g, (c) => (c === "&" ? "&amp;" : c === "<" ? "&lt;" : "&gt;"));
}

export function escapeAttr(s: string): string {
  return escapeText(s).replace(/"/g, "&quot;");
}

/** 値が undefined の属性は出力しない。 */
export function attrs(record: Record<string, string | number | boolean | undefined>): string {
  let out = "";
  for (const [k, v] of Object.entries(record)) {
    if (v === undefined) continue;
    const s = typeof v === "boolean" ? (v ? "1" : "0") : String(v);
    out += ` ${k}="${escapeAttr(s)}"`;
  }
  return out;
}

/**
 * Return why XML that an extension wrote is not well-formed, or undefined when it is. A fragment is markup inside a
 * part, where the a, r and p prefixes are in scope; other XML is a whole part.
 */
export function xmlError(xml: string, fragment: boolean): string | undefined {
  const parser = fragment ? new SaxesParser({ xmlns: true, fragment, additionalNamespaces: NS }) : new SaxesParser({ xmlns: true });
  try {
    parser.write(xml).close();
    return undefined;
  } catch (error) {
    return error instanceof Error ? error.message : String(error);
  }
}
