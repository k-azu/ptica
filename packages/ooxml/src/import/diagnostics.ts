import type { Diagnostic } from "@ptica/core/app-api";

export interface ImportSource {
  part: string;
  slideNumber?: number;
  /** The ID of the imported element that the diagnostic is about. */
  elementId?: string;
}

export interface ImportDiagnostic extends Diagnostic {
  source: ImportSource;
  action: "omitted" | "approximated" | "image" | "missing";
  count: number;
}

/** Reports a diagnostic at the location the reporter was made for. */
export type Warn = (code: string, message: string, action?: ImportDiagnostic["action"]) => void;

export class PptxImportError extends Error {
  readonly code: string;
  readonly part: string | undefined;
  constructor(code: string, message: string, part?: string) {
    super(message);
    this.code = code;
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
