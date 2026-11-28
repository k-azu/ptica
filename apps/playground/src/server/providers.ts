// 使う LLM の API を選び、API キーを取り出す。
//
// - LLM_PROVIDER（openai / anthropic）で選ぶ。なければ、キーかキーを出すコマンドがある方（OpenAI を優先）
// - キーは <名前>_API_KEY、なければ <名前>_API_KEY_COMMAND を実行した標準出力（例: pass show openai/api_key）。
//   コマンドは起動時に1回だけ実行し、キーはこのプロセスのメモリにだけ持つ
import { spawnSync } from "node:child_process";
import { claudeProvider } from "./claude.ts";
import { openaiProvider } from "./openai.ts";
import type { Provider } from "./types.ts";

type Env = Record<string, string | undefined>;
type RunCommand = (command: string) => { ok: true; stdout: string } | { ok: false; message: string };

const PROVIDERS = {
  openai: { env: "OPENAI", create: (key: string, env: Env) => openaiProvider(key, env.OPENAI_MODEL || undefined) },
  anthropic: { env: "ANTHROPIC", create: (key: string, env: Env) => claudeProvider(key, env.ANTHROPIC_MODEL || undefined) },
} as const;

export type ProviderSelection = { provider: Provider } | { provider: null; reason: string };

export function selectProvider(env: Env = process.env, run: RunCommand = runCommand): ProviderSelection {
  const configured = (name: keyof typeof PROVIDERS) =>
    Boolean(env[`${PROVIDERS[name].env}_API_KEY`] || env[`${PROVIDERS[name].env}_API_KEY_COMMAND`]);
  const requested = env.LLM_PROVIDER?.toLowerCase();
  if (requested && !(requested in PROVIDERS))
    return { provider: null, reason: `LLM_PROVIDER は openai か anthropic を指定してください: ${requested}` };
  const name = (requested as keyof typeof PROVIDERS | undefined) ?? (["openai", "anthropic"] as const).find(configured);
  if (!name) {
    return {
      provider: null,
      reason:
        "API キーが設定されていません（OPENAI_API_KEY か OPENAI_API_KEY_COMMAND、または ANTHROPIC_API_KEY か ANTHROPIC_API_KEY_COMMAND）",
    };
  }
  const prefix = PROVIDERS[name].env;
  let key = env[`${prefix}_API_KEY`];
  const command = env[`${prefix}_API_KEY_COMMAND`];
  if (!key && command) {
    const result = run(command);
    if (!result.ok) return { provider: null, reason: `${prefix}_API_KEY_COMMAND が失敗しました: ${result.message}` };
    key = result.stdout.trim().split("\n")[0]; // pass などは2行目以降に補足を書けるので、1行目だけを使う
  }
  if (!key) return { provider: null, reason: `${prefix}_API_KEY が空です` };
  return { provider: PROVIDERS[name].create(key, env) };
}

/** シェルでコマンドを実行する。パスフレーズを端末で聞けるよう（pinentry-tty など）、標準入力とエラー出力は端末につなぐ。 */
function runCommand(command: string): ReturnType<RunCommand> {
  const r = spawnSync(command, { shell: true, stdio: ["inherit", "pipe", "inherit"], encoding: "utf8", timeout: 120_000 });
  if (r.error) return { ok: false, message: r.error.message };
  if (r.status !== 0) return { ok: false, message: `終了コード ${r.status}` };
  return { ok: true, stdout: r.stdout };
}
