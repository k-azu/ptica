import { OperationError } from "@ptica/core/app-api";
import { strToU8 } from "fflate";
import { PptxArchive } from "./import/archive.ts";
import { ImportDiagnostics } from "./import/diagnostics.ts";
import { xmlText } from "./import/encoding.ts";
import { relationshipsPart, targetPart } from "./import/paths.ts";
import { children, expandedName, NS, readXml, type XmlNode } from "./import/xml.ts";

const sheetNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

/** The letters that name a sheet column, from its number counted from 1: A for 1, AA for 27. */
export function columnName(number: number): string {
  let result = "";
  for (let value = number; value > 0; value = Math.floor((value - 1) / 26)) result = String.fromCharCode(65 + ((value - 1) % 26)) + result;
  return result;
}
/** The number, counted from 1, of the sheet column that letters name. */
export function columnNumber(letters: string): number {
  let number = 0;
  for (const letter of letters) number = number * 26 + letter.charCodeAt(0) - 64;
  return number;
}

function address(ref: string) {
  const match = /^\$?([A-Z]{1,3})\$?([1-9][0-9]{0,6})$/.exec(ref);
  if (!match) throw new OperationError("unsupported-workbook", "Cannot determine the sheet cell range.");
  return { col: columnNumber(match[1]!), row: Number(match[2]) };
}

/** 埋め込みブックの指定した数値セルだけを更新する。数式や他のシートは再生成しない。 */
export function updateChartWorkbook(bytes: Uint8Array, sheetName: string, changes: ReadonlyMap<string, number>): Uint8Array {
  if (!changes.size) return bytes;
  const archive = new PptxArchive(bytes);
  if (archive.names().some((name) => name.toLowerCase().startsWith("_xmlsignatures/")))
    throw new OperationError("unsupported-workbook", "A signed embedded workbook cannot be changed.");
  const context = { limits: archive.limits, diagnostics: new ImportDiagnostics(archive.limits.diagnostics), nodes: 0 };
  const xml = (part: string) => readXml(archive.read(part, archive.limits.xmlPartBytes), part, context);
  const relation = (owner: string, type: string, id?: string) => {
    const refs = children(xml(relationshipsPart(owner)), NS.packageRelationships, "Relationship").filter(
      (r) =>
        r.attributes.Type === `${NS.relationships}/${type}` &&
        r.attributes.TargetMode !== "External" &&
        (id === undefined || r.attributes.Id === id),
    );
    if (refs.length !== 1 || !refs[0]!.attributes.Target)
      throw new OperationError("unsupported-workbook", "Cannot resolve the internal reference of the embedded workbook.");
    return targetPart(owner, refs[0]!.attributes.Target);
  };
  const workbook = relation("", "officeDocument");
  const sheets = children(xml(workbook), sheetNs, "sheets").flatMap((list) => children(list, sheetNs, "sheet"));
  const matches = sheets.filter((sheet) => sheet.attributes.name === sheetName);
  const id = matches.length === 1 && matches[0]!.attributes[expandedName(NS.relationships, "id")];
  if (!id) throw new OperationError("unsupported-workbook", "The sheet referenced by the chart was not found.");
  const sheet = relation(workbook, "worksheet", id);
  const source = archive.read(sheet, archive.limits.xmlPartBytes);
  const text = xmlText(source, sheet);
  const starts = new WeakMap<XmlNode, number>();
  const root = readXml(source, sheet, context, (node, start) => {
    if (node.namespace === sheetNs && node.name === "v") starts.set(node, start);
  });
  const targets = [...changes.keys()].map(address);
  const pending = new Map(changes);
  const edits: { start: number; end: number; value: number }[] = [];
  for (const data of children(root, sheetNs, "sheetData"))
    for (const row of children(data, sheetNs, "row"))
      for (const cell of children(row, sheetNs, "c")) {
        const ref = cell.attributes.r ?? "";
        const formulas = children(cell, sheetNs, "f");
        for (const formula of formulas) {
          const range = formula.attributes.ref;
          if (!range) continue;
          const bounds = range.split(":");
          if (bounds.length > 2) throw new OperationError("unsupported-workbook", "Cannot determine the cell range of the formula.");
          const a = address(bounds[0]!),
            b = address(bounds[1] ?? bounds[0]!);
          if (targets.some((t) => t.col >= a.col && t.col <= b.col && t.row >= a.row && t.row <= b.row))
            throw new OperationError("unsupported-workbook", `Cannot change the formula range: ${range}`);
        }
        if (!changes.has(ref)) continue;
        if (formulas.length) throw new OperationError("unsupported-workbook", `Cannot change a formula cell: ${ref}`);
        const values = children(cell, sheetNs, "v");
        const start = values.length === 1 ? starts.get(values[0]!) : undefined;
        const end = start === undefined ? -1 : text.indexOf("<", start);
        const value = pending.get(ref);
        if (
          start === undefined ||
          end < start ||
          !text.startsWith("</", end) ||
          !text.slice(start, end).trim() ||
          !Number.isFinite(Number(text.slice(start, end))) ||
          ![undefined, "n"].includes(cell.attributes.t) ||
          value === undefined ||
          !Number.isFinite(value)
        )
          throw new OperationError("unsupported-workbook", `Cannot find an editable numeric cell: ${ref}`);
        edits.push({ start, end, value });
        pending.delete(ref);
      }
  if (pending.size) throw new OperationError("unsupported-workbook", "No cell corresponds to the chart value.");
  let offset = 0;
  const chunks: string[] = [];
  for (const edit of edits) {
    chunks.push(text.slice(offset, edit.start), String(edit.value));
    offset = edit.end;
  }
  chunks.push(text.slice(offset));
  const result = chunks.join("").replace(/^(<\?xml\s[^?]*\bencoding\s*=\s*["'])utf-16(?:be|le)?/i, "$1UTF-8");
  return archive.withPart(sheet, strToU8(result));
}
