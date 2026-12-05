import { createHash } from "node:crypto";
import { DEFAULT_MAX_DOCUMENT_BYTES } from "@ptica/extension-office/document";

// The backups of unsaved slide documents, which VS Code keeps for hot exit. A backup is this line, the length of a JSON
// header as a 32-bit big-endian number, the header, and the backup of the document's format. Backups of earlier builds
// have no header.
const BACKUP_MAGIC = new TextEncoder().encode("PTICA BACKUP\n");
/** The SHA-256 of the file the unsaved edits were made on, and whether they were made on other content than the file's. */
export interface BackupHeader {
  disk: string;
  outdated: boolean;
}
/** The largest backup the extension writes and reads, as for the .ptica archives of the SDK. */
export const MAX_BACKUP_BYTES = DEFAULT_MAX_DOCUMENT_BYTES;

/**
 * Refuse a backup larger than the extension reads back. VS Code then asks to save the document when it closes, instead
 * of writing a backup that would not be restored.
 */
export function checkBackupSize(bytes: number): void {
  if (bytes > MAX_BACKUP_BYTES) throw new Error("The unsaved edits are too large to back up. Save the document.");
}
export function encodeBackup(header: BackupHeader, payload: Uint8Array): Uint8Array {
  const json = new TextEncoder().encode(JSON.stringify(header));
  const start = BACKUP_MAGIC.length + 4;
  checkBackupSize(start + json.length + payload.length);
  const bytes = new Uint8Array(start + json.length + payload.length);
  bytes.set(BACKUP_MAGIC);
  new DataView(bytes.buffer).setUint32(BACKUP_MAGIC.length, json.length);
  bytes.set(json, start);
  bytes.set(payload, start + json.length);
  return bytes;
}
export function decodeBackup(bytes: Uint8Array): { header?: BackupHeader; payload: Uint8Array } {
  if (bytes.length < BACKUP_MAGIC.length + 4 || !BACKUP_MAGIC.every((byte, index) => bytes[index] === byte)) return { payload: bytes };
  const length = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength).getUint32(BACKUP_MAGIC.length);
  const start = BACKUP_MAGIC.length + 4;
  const header = JSON.parse(new TextDecoder().decode(bytes.subarray(start, start + length))) as BackupHeader;
  if (typeof header.disk !== "string" || typeof header.outdated !== "boolean") throw new Error("Invalid backup header.");
  return { header, payload: bytes.subarray(start + length) };
}

// A ZIP archive starts with a local file header.
export const isArchive = (bytes: Uint8Array) => bytes[0] === 0x50 && bytes[1] === 0x4b && bytes[2] === 3 && bytes[3] === 4;
export const sha256 = (bytes: Uint8Array) => createHash("sha256").update(bytes).digest("hex");
