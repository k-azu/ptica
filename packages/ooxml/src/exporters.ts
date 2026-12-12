import { type Deck, validateDeck } from "@ptica/core/app-api";
import type { ExportResult } from "./export.ts";

export interface DocumentExporter {
  id: string;
  label: string;
  mimeType: string;
  extension: string;
  export(deck: Deck): ExportResult<Uint8Array> | Promise<ExportResult<Uint8Array>>;
}
/** 保存先を持たないホスト単位の出力登録。差替え時は新しいRegistryを作る。 */
export class ExporterRegistry {
  readonly #exporters = new Map<string, DocumentExporter>();
  constructor(exporters: readonly DocumentExporter[]) {
    for (const exporter of exporters) {
      if (!exporter.id || this.#exporters.has(exporter.id)) throw new Error(`Invalid or duplicate exporter: ${exporter.id}`);
      this.#exporters.set(exporter.id, Object.freeze({ ...exporter }));
    }
  }
  list() {
    return [...this.#exporters.values()].map(({ id, label, mimeType, extension }) => ({ id, label, mimeType, extension }));
  }
  async export(id: string, deck: Deck): Promise<ExportResult<Uint8Array>> {
    const exporter = this.#exporters.get(id);
    if (!exporter) throw new Error(`No exporter: ${id}`);
    const errors = validateDeck(deck).filter((d) => d.severity === "error");
    if (errors.length) throw new Error(`The document to export is invalid: ${errors.map((d) => d.message).join(" / ")}`);
    const snapshot: Deck = JSON.parse(JSON.stringify(deck));
    const freeze = (value: unknown): void => {
      if (value && typeof value === "object") {
        for (const child of Object.values(value)) freeze(child);
        Object.freeze(value);
      }
    };
    freeze(snapshot);
    const result = await exporter.export(snapshot);
    if (!(result.data instanceof Uint8Array) || !Array.isArray(result.diagnostics))
      throw new Error("The exporter returned an invalid result.");
    return { data: result.data.slice(), diagnostics: JSON.parse(JSON.stringify(result.diagnostics)) };
  }
}
