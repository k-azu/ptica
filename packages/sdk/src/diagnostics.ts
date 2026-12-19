import type { Diagnostic } from "@ptica/core";

/**
 * The findings of the checks of the core and of the drawings, each once. The checks of a drawing may run the checks of
 * the core again on the drawing view, such as the Office validateDeck, and a finding that both report counts once: PPTX
 * import counts the occurrences of each, and errors join their messages.
 */
export function distinctDiagnostics(diagnostics: readonly Diagnostic[]): Diagnostic[] {
  const seen = new Set<string>();
  return diagnostics.filter((d) => {
    const key = JSON.stringify(d);
    if (seen.has(key)) return false;
    seen.add(key);
    return true;
  });
}
