// Identify private paths, connection details and machine-specific metadata in text.
// The repository-policy integration tests apply these rules to repository files and commit messages.

export interface RepositoryViolation {
  line: number;
  rule: string;
}

export function repositoryViolations(path: string, text: string): RepositoryViolation[] {
  const rules: [string, RegExp][] = [
    ["Personal home directory", /(?:\/(?:home|Users)\/|\b[a-z]:[\\/]+Users[\\/]+)[^\s<>$"'`/\\]+/i],
    [
      "Machine-specific drive or share path",
      /(?:\/(?:mnt\/[a-z]|Volumes)\/|(?:^|[\s"'`(=:]|file:\/{2,3})[a-z]:[\\/]+)(?!Windows(?:[\\/]|\b)|[<>$])[^\s<>"'`]+/i,
    ],
    ["Personal cloud storage location", /(?:OneDrive|マイドライブ)[\\/]/i],
    ["Personal connection endpoint", /\b[\w.-]+@(?:[\w-]+\.)*(?:local|internal|lan)\b/i],
  ];
  if (path.endsWith(".json")) {
    rules.push(["Measured machine configuration", /"(?:cpu|ramMiB|hostname|homeDir|reportedEnvironment)"\s*:/]);
  }
  return text
    .split(/\r?\n/)
    .flatMap((line, index) =>
      rules.filter(([, pattern]) => pattern.test(line.replace(/\\+/g, "/"))).map(([rule]) => ({ line: index + 1, rule })),
    );
}
