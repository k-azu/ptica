import { type Diagnostic, OperationError } from "@ptica/core/app-api";

/**
 * Export refused the document, with the code invalid-document. Each diagnostic names the cause, and its path is the
 * position of the element in the document when one element is the cause, such as a custom element that its writer could
 * not convert.
 */
export class DeckValidationError extends OperationError {
  readonly diagnostics: Diagnostic[];
  constructor(diagnostics: Diagnostic[], options?: ErrorOptions) {
    // The message carries each reason, since hosts often show only the message of an error.
    super(
      "invalid-document",
      `The document has ${diagnostics.length} errors: ${diagnostics.map((d) => `${d.code} (${d.message})`).join(", ")}`,
      options,
    );
    this.name = "DeckValidationError";
    this.diagnostics = diagnostics;
  }
}

/**
 * Run the writing of one element, and turn an error other than DeckValidationError, such as one that an extension's
 * writer throws, into a DeckValidationError that names the element by ID. The export then gives its position, so a
 * host can tell which element failed.
 */
export function writingElement<T>(element: { id: string; type: string; extension?: string }, write: () => T): T {
  try {
    return write();
  } catch (error) {
    if (error instanceof DeckValidationError) throw error;
    const kind = element.type === "custom" && element.extension ? element.extension : element.type;
    const reason = error instanceof Error ? error.message : String(error);
    throw new DeckValidationError(
      [
        {
          severity: "error",
          code: "element-export-failed",
          message: `Could not export the element ${element.id} (${kind}): ${reason}`,
          path: ["elements", element.id],
        },
      ],
      { cause: error },
    );
  }
}
