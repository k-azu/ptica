import { type Diagnostic, OperationError } from "@ptica/core/app-api";

export interface ImportSource {
  part: string;
  slideNumber?: number;
  /** The ID of the imported element that the diagnostic is about. */
  elementId?: string;
}

/**
 * What the import could not keep as the PPTX has it. The code names what the PPTX holds, and action names what the
 * import did with it, so one code can be omitted in one place and approximated in another:
 *
 * - unsupported-*: content that is valid but that the document model cannot keep, such as an unknown value or a
 *   combination of settings.
 * - invalid-*: content outside what the format allows, such as an out-of-range value that the import clamped.
 * - missing-*: content that the PPTX needs but does not hold, such as a part that a relationship names or the position
 *   of an element.
 *
 * Two codes ask the host to act and are named for that: table-row-height-pending (call prepareImportedTables) and
 * diagnostics-truncated (the import stopped recording diagnostics at its limit). The import also reports what the
 * document checks of core find in the imported document, under their own codes, such as line-with-text.
 */
export interface ImportDiagnostic extends Diagnostic {
  source: ImportSource;
  action: "omitted" | "approximated" | "image" | "missing";
  /** How many times the import found it. When it is 2 or more, source and path name the first place. */
  count: number;
}

/** A code that a reader reports, named as ImportDiagnostic describes. */
export type ImportCode = `unsupported-${string}` | `invalid-${string}` | `missing-${string}` | "table-row-height-pending";

/** Reports a diagnostic at the location the reporter was made for. */
export type Warn = (code: ImportCode, message: string, action?: ImportDiagnostic["action"]) => void;

/** Import refused the PPTX. part names the part that holds the cause, when one does. */
export class PptxImportError extends OperationError {
  readonly part: string | undefined;
  constructor(code: string, message: string, part?: string, options?: ErrorOptions) {
    super(code, message, options);
    this.part = part;
    this.name = "PptxImportError";
  }
}

export class ImportDiagnostics {
  readonly items: ImportDiagnostic[] = [];
  private readonly groups = new Map<string, ImportDiagnostic>();
  private readonly limit: number;

  constructor(limit: number) {
    this.limit = limit;
  }

  /** path locates the diagnostic in the imported document when the caller knows it, as document checks do. */
  add(code: string, message: string, source: ImportSource, action: ImportDiagnostic["action"], path: Diagnostic["path"] = []): void {
    const key = JSON.stringify([code, source.part, action, message]);
    const existing = this.groups.get(key);
    if (existing) {
      existing.count++;
      return;
    }
    if (this.items.length >= this.limit) {
      const last = this.items.at(-1)!;
      if (last.code !== "diagnostics-truncated") {
        this.groups.delete(JSON.stringify([last.code, last.source.part, last.action, last.message]));
        last.code = "diagnostics-truncated";
        last.message = "Aggregated further diagnostics because the diagnostic limit was reached.";
        last.source = { part: "" };
        last.action = "omitted";
        last.path = [];
      }
      last.count++;
      return;
    }
    const diagnostic: ImportDiagnostic = {
      severity: "warning",
      code,
      message,
      path,
      source: { ...source },
      action,
      count: 1,
    };
    this.items.push(diagnostic);
    this.groups.set(key, diagnostic);
  }

  /** Returns a reporter whose diagnostics name source, approximated unless the call says otherwise. */
  reporter(source: ImportSource): Warn {
    return (code, message, action = "approximated") => this.add(code, message, source, action);
  }
}
