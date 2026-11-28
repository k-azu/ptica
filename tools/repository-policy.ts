// Identify private paths, connection details and machine-specific metadata in text.
// The repository-policy integration tests apply these rules to repository files and commit messages.

export interface RepositoryViolation {
  line: number;
  rule: string;
}

export function repositoryViolations(path: string, text: string): RepositoryViolation[] {
  const rules: [string, RegExp][] = [
    ["個人のホームディレクトリ", /(?:\/(?:home|Users)\/|\b[a-z]:[\\/]+Users[\\/]+)[^\s<>$"'`/\\]+/i],
    [
      "端末固有のドライブ・共有パス",
      /(?:\/(?:mnt\/[a-z]|Volumes)\/|(?:^|[\s"'`(=:]|file:\/{2,3})[a-z]:[\\/]+)(?!Windows(?:[\\/]|\b)|[<>$])[^\s<>"'`]+/i,
    ],
    ["個人用クラウドの保存場所", /(?:OneDrive|マイドライブ)[\\/]/i],
    ["個人の接続先", /\b[\w.-]+@(?:[\w-]+\.)*(?:local|internal|lan)\b/i],
  ];
  if (path.endsWith(".json")) {
    rules.push(["端末構成の実測値", /"(?:cpu|ramMiB|hostname|homeDir|reportedEnvironment)"\s*:/]);
  }
  return text
    .split(/\r?\n/)
    .flatMap((line, index) =>
      rules.filter(([, pattern]) => pattern.test(line.replace(/\\+/g, "/"))).map(([rule]) => ({ line: index + 1, rule })),
    );
}
