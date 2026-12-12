import Type, { type TStringOptions } from "typebox";

/**
 * Text that a PPTX part can hold. XML 1.0 cannot represent the C0 control characters other than tab, line feed and
 * carriage return, or U+FFFE and U+FFFF, even as character references, and UTF-8 cannot encode a lone surrogate.
 * The pattern matches code points, as JSON Schema patterns do, so a surrogate pair is one allowed character.
 */
export const XML_TEXT_PATTERN = "^[^\\u0000-\\u0008\\u000B\\u000C\\u000E-\\u001F\\uD800-\\uDFFF\\uFFFE\\uFFFF]*$";

/** A string that a PPTX part can hold, with the given length limits. */
export function xmlText(options: Omit<TStringOptions, "pattern"> = {}) {
  return Type.String({ ...options, pattern: XML_TEXT_PATTERN });
}

// biome-ignore lint/suspicious/noControlCharactersInRegex: these are the characters to remove.
const INVALID_XML_CHARACTERS = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g;
/** U+FFFD, which a UTF-8 encoder writes for a lone surrogate. */
const REPLACEMENT_CHARACTER = String.fromCharCode(0xfffd);
const LONE_SURROGATE = /[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g;

/**
 * Remove the characters that XML 1.0 cannot represent and replace each lone surrogate with U+FFFD, as a UTF-8
 * encoder would. Converts text from documents written before the schema excluded them.
 */
export function toXmlText(text: string): string {
  return text.replace(INVALID_XML_CHARACTERS, "").replace(LONE_SURROGATE, REPLACEMENT_CHARACTER);
}
