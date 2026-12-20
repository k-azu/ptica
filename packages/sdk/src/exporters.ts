import { type Deck, type Diagnostic, OperationError, validateDeck } from "@ptica/core";
import type { ExportResult } from "@ptica/ooxml";
import type { DocumentExporter } from "./index.ts";

/** The exports of an SDK to formats other than PPTX. It has no state, so a host that changes them creates a new SDK. */
export class ExporterRegistry {
  readonly #exporters = new Map<string, DocumentExporter>();
  readonly #checks: readonly ((deck: Deck) => Diagnostic[])[];
  /** extensionChecks are the checks of the document beyond those of the core, such as the data of each extension. */
  constructor(exporters: readonly DocumentExporter[], extensionChecks: (deck: Deck) => Diagnostic[]) {
    // Those of the extensions read the document as the core defines it, so the core's come first.
    this.#checks = [validateDeck, extensionChecks];
    for (const exporter of exporters) {
      if (!exporter.id || this.#exporters.has(exporter.id))
        throw new OperationError(exporter.id ? "duplicate-id" : "invalid-id", `Invalid or duplicate exporter: ${exporter.id}`);
      this.#exporters.set(exporter.id, Object.freeze({ ...exporter }));
    }
  }
  list() {
    return [...this.#exporters.values()].map(({ id, label, mimeType, extension }) => ({ id, label, mimeType, extension }));
  }
  async export(id: string, deck: Deck): Promise<ExportResult<Uint8Array>> {
    const exporter = this.#exporters.get(id);
    if (!exporter) throw new OperationError("not-found", `No exporter: ${id}`);
    for (const check of this.#checks) {
      const errors = check(deck).filter((d) => d.severity === "error");
      if (errors.length)
        throw new OperationError("invalid-document", `The document to export is invalid: ${errors.map((d) => d.message).join(" / ")}`);
    }
    const snapshot: Deck = JSON.parse(JSON.stringify(deck));
    const freeze = (value: unknown): void => {
      if (value && typeof value === "object") {
        for (const child of Object.values(value)) freeze(child);
        Object.freeze(value);
      }
    };
    freeze(snapshot);
    let result: ExportResult<Uint8Array>;
    try {
      result = await exporter.export(snapshot);
    } catch (error) {
      // An error that names no code, such as one from a library the exporter uses, gets one, as in Editor.command.
      if (error instanceof OperationError) throw error;
      throw new OperationError("extension-export", error instanceof Error ? error.message : String(error), { cause: error });
    }
    if (!(result?.data instanceof Uint8Array) || !Array.isArray(result.diagnostics))
      throw new OperationError("extension-export", "The exporter returned an invalid result.");
    return { data: result.data.slice(), diagnostics: JSON.parse(JSON.stringify(result.diagnostics)) };
  }
}
