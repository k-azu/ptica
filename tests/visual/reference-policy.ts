export interface ReferencePolicy {
  kind: "desktop" | "web" | "pipeline";
  label: string;
  required: boolean;
}

/** PowerPoint互換性の合否はデスクトップ版を正とする。Web版は計測結果だけを残す。 */
export function referencePolicy(value = "desktop"): ReferencePolicy {
  if (value === "desktop") return { kind: "desktop", label: "PowerPointデスクトップ版（主基準）", required: true };
  if (value === "web") return { kind: "web", label: "PowerPoint Web版（参考・合否対象外）", required: false };
  throw new Error(`参照の種類は desktop または web を指定してください: ${value}`);
}

export function comparisonExitCode(passed: boolean, policy: ReferencePolicy): number {
  return policy.required && !passed ? 1 : 0;
}
