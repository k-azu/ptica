import type { Diagnostic } from "@ptica/core/app-api";

export interface ImportSource {
  part: string;
  slideNumber?: number;
  elementId?: string;
}

export interface ImportDiagnostic extends Diagnostic {
  source: ImportSource;
  action: "omitted" | "approximated" | "image" | "missing";
  count: number;
}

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
  location: ImportSource | undefined;
  private readonly groups = new Map<string, ImportDiagnostic>();
  private readonly limit: number;

  constructor(limit: number) {
    this.limit = limit;
  }

  add(code: string, message: string, part: string, action: ImportDiagnostic["action"]): void {
    const key = JSON.stringify([code, part, action]);
    const existing = this.groups.get(key);
    if (existing) {
      existing.count++;
      return;
    }
    if (this.items.length >= this.limit) {
      const last = this.items.at(-1)!;
      if (last.code !== "diagnostics-truncated") {
        this.groups.delete(JSON.stringify([last.code, last.source.part, last.action]));
        last.code = "diagnostics-truncated";
        last.message = "Aggregated further diagnostics because the diagnostic limit was reached.";
        last.source = { part: "" };
        last.action = "omitted";
      }
      last.count++;
      return;
    }
    const diagnostic: ImportDiagnostic = {
      severity: "warning",
      code,
      message,
      path: [],
      source: this.location?.part === part ? { ...this.location } : { part },
      action,
      count: 1,
    };
    this.items.push(diagnostic);
    this.groups.set(key, diagnostic);
  }
}
