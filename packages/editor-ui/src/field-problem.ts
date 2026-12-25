// What stands below a field whose value cannot be taken.
import { isNumberField, numberProblem } from "./number-field.ts";

type Field = HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement;

/**
 * Why a field holds no value to apply, in the words of the editor UI, or undefined when it holds one: a number field with
 * no number or one out of its limits, or a field that fails its HTML validation.
 */
export function fieldProblem(field: Field): string | undefined {
  if (isNumberField(field)) return numberProblem(field);
  const { validity } = field;
  if (validity.valueMissing) return "値を入力してください";
  return validity.valid ? undefined : field.validationMessage;
}

/** Says below a field why its value cannot be taken, or takes that away when problem is undefined. */
export function showFieldProblem(field: HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement, problem: string | undefined): void {
  const shown = problems.get(field);
  if (problem === undefined) {
    shown?.remove();
    problems.delete(field);
    field.removeAttribute("aria-invalid");
    field.removeAttribute("aria-describedby");
    return;
  }
  const node = shown ?? field.ownerDocument.createElement("span");
  if (node.textContent !== problem) node.textContent = problem;
  if (shown) return;
  node.id = `pg-field-problem-${++nextProblem}`;
  node.className = "pg-field-problem";
  node.setAttribute("role", "alert");
  problems.set(field, node);
  const row = field.closest(".pg-row") ?? field.closest("label");
  if (row) row.append(node);
  else (field.closest(".pg-control") ?? field).after(node);
  field.setAttribute("aria-invalid", "true");
  field.setAttribute("aria-describedby", node.id);
}
const problems = new WeakMap<Field, HTMLElement>();
let nextProblem = 0;
