// Windows版PowerPointをCOMで操作するPowerShellスクリプトを、WindowsとWSLのどちらからでも同じ手順で呼ぶ。
import { execFileSync } from "node:child_process";
import { existsSync, readFileSync } from "node:fs";
import { resolve } from "node:path";
import { fileURLToPath } from "node:url";

const here = fileURLToPath(new URL(".", import.meta.url));
const SYSTEM_POWERSHELL = "/mnt/c/Windows/System32/WindowsPowerShell/v1.0/powershell.exe";
/** PowerPointの出力1回の上限。超えたら画面上のダイアログで止まっている可能性が高い。 */
export const POWERPOINT_TIMEOUT_MS = 180_000;
/** `export-powerpoint.ps1`がPowerPointのCOMを起動できなかったときの終了コード。 */
export const POWERPOINT_UNAVAILABLE = 3;

const REQUIREMENT = "Windows版PowerPointのある環境（WindowsかWSL）で実行してください";

export function windowsPath(path: string): string {
  if (process.platform === "win32") return path;
  try {
    return execFileSync("wslpath", ["-w", path], { encoding: "utf8" }).trim();
  } catch (error) {
    throw new Error(powerShellFailure(error), { cause: error });
  }
}

/** 実行の失敗を、利用者が次に取る行動の分かる文に直す。 */
export function powerShellFailure(error: unknown): string {
  const { code, status } = error as { code?: string; status?: number | null };
  if (code === "ENOENT") return `PowerShellまたはwslpathが見つかりません。${REQUIREMENT}`;
  if (code === "ETIMEDOUT")
    // 止めたPowerShellの後始末は動かないため、検証用の文書は非表示で開いたまま、マクロの設定も戻っていない。
    return "PowerPointが応答しません。表示されていないダイアログで止まっている可能性があります。PowerPointを終了してから再実行してください（検証用の文書が非表示で残り、マクロの無効化も戻っていません）。自動では再試行しません。";
  // スクリプトがCOMの起動に失敗したことを終了コードで伝える。
  if (status === POWERPOINT_UNAVAILABLE) return `PowerPointをCOMで起動できません。${REQUIREMENT}`;
  return `PowerShellの実行に失敗しました: ${(error as Error).message}`;
}

function powerShell(): string {
  return process.platform !== "win32" && existsSync(SYSTEM_POWERSHELL) ? SYSTEM_POWERSHELL : "powershell.exe";
}

/**
 * PowerShellスクリプトを実行する。WSLから起動したWindowsのプロセスはタイムアウトで終了しないため、
 * スクリプトが`pidFile`へ書いたPIDを終了させる。PowerPoint自体は利用者の文書と共有するので終了しない。
 */
export function runPowerShell(script: string, args: string[], options: { timeout: number; pidFile?: string }): void {
  // パスの変換の失敗はwindowsPathが報告する。PowerShellの実行の失敗と取り違えないよう、先に変換する。
  const file = windowsPath(script);
  try {
    execFileSync(powerShell(), ["-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", file, ...args], {
      stdio: "inherit",
      timeout: options.timeout,
    });
  } catch (error) {
    const timedOut = (error as { code?: string }).code === "ETIMEDOUT";
    if (timedOut && options.pidFile && existsSync(options.pidFile)) {
      const pid = readFileSync(options.pidFile, "utf8").trim();
      // 自分が起動したPowerShellだけを止める。すでに終了していれば何もしない。
      if (/^\d+$/u.test(pid))
        try {
          execFileSync(process.platform === "win32" ? "taskkill" : "taskkill.exe", ["/PID", pid, "/F"], { stdio: "ignore" });
        } catch {}
    }
    throw new Error(powerShellFailure(error), { cause: error });
  }
}

export interface PowerPointReference {
  pptxSha256: string;
  powerpoint: string;
  width: number;
  height: number;
  pngs: string[];
  pdf: string;
}

/** `export-powerpoint.ps1`の出力を読み、比較に使うファイルがそろっているか確かめる。 */
export function readPowerPointReference(directory: string): PowerPointReference {
  const file = resolve(directory, "positions.json");
  if (!existsSync(file)) throw new Error(`PowerPointの出力がありません: ${file}`);
  const json = JSON.parse(readFileSync(file, "utf8").replace(/^﻿/u, "")) as Record<string, unknown>;
  return parsePowerPointReference(json, directory, existsSync);
}

export function parsePowerPointReference(
  json: Record<string, unknown>,
  directory: string,
  exists: (path: string) => boolean,
): PowerPointReference {
  if (json.kind !== "powerpoint-slide-export-png") throw new Error("PowerPointの直接PNG出力ではありません");
  if (typeof json.pdf !== "string") throw new Error("PowerPointのPDF出力がありません。export-powerpoint.ps1 で出力し直してください");
  const { pptxSha256, width, height, powerpoint } = json;
  if (typeof pptxSha256 !== "string" || !/^[0-9a-f]{64}$/u.test(pptxSha256)) throw new Error("比較元PPTXのハッシュがありません");
  if (typeof powerpoint !== "string" || !powerpoint.trim()) throw new Error("Missing PowerPoint version in desktop reference");
  if (!Number.isInteger(width) || !Number.isInteger(height)) throw new Error("PowerPointの出力の寸法が不正です");
  const slides = json.slides as { page: number; file: string }[] | undefined;
  if (!Array.isArray(slides) || slides.length === 0) throw new Error("PowerPointの出力にスライドがありません");
  const pngs = slides.map((slide, index) => {
    if (slide.page !== index + 1 || slide.file !== `slide-${index + 1}.png`) throw new Error("PowerPointのPNGの順序が不正です");
    return resolve(directory, slide.file);
  });
  const pdf = resolve(directory, json.pdf);
  for (const path of [...pngs, pdf]) if (!exists(path)) throw new Error(`PowerPointの出力がありません: ${path}`);
  return { pptxSha256, powerpoint, width: width as number, height: height as number, pngs, pdf };
}

/** PPTXをPowerPointで開き、直接PNG・PDF・行位置を新しいディレクトリへ出力する。 */
export function exportPowerPoint(pptx: string, directory: string, width: number): PowerPointReference {
  if (existsSync(directory)) throw new Error(`出力先がすでに存在します: ${directory}`);
  runPowerShell(
    resolve(here, "export-powerpoint.ps1"),
    ["-InputFile", windowsPath(pptx), "-OutputDirectory", windowsPath(directory), "-Width", String(width)],
    { timeout: POWERPOINT_TIMEOUT_MS, pidFile: resolve(directory, "powershell.pid") },
  );
  return readPowerPointReference(directory);
}
