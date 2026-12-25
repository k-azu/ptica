import { iconButton } from "./icon-controls.ts";

/** How far an arrow key goes. For fingers the style sheet lays some grids out in other columns, or with rows for columns. */
function steps(grid: HTMLElement, columns: number): { across: number; down: number } {
  const { gridAutoFlow, gridTemplateColumns, gridTemplateRows } = grid.ownerDocument.defaultView!.getComputedStyle(grid);
  const turned = gridAutoFlow === "column";
  const tracks = (turned ? gridTemplateRows : gridTemplateColumns).split(" ");
  const line = tracks.every((track) => track.endsWith("px")) ? tracks.length : columns;
  return turned ? { across: line, down: 1 } : { across: 1, down: line };
}

/** Moves the focus in a grid of samples by the arrow keys. Tab stops at the grid once. */
function gridKeys(grid: HTMLElement, columns: number): void {
  const cells = [...grid.querySelectorAll<HTMLButtonElement>("button")];
  const stop = cells.find((cell) => cell.getAttribute("aria-checked") === "true") ?? cells[0];
  for (const cell of cells) cell.tabIndex = cell === stop ? 0 : -1;
  grid.addEventListener("keydown", (event) => {
    const index = cells.indexOf(grid.ownerDocument.activeElement as HTMLButtonElement);
    const { across, down } = steps(grid, columns);
    const next = {
      ArrowLeft: index - across,
      ArrowRight: index + across,
      ArrowUp: index - down,
      ArrowDown: index + down,
      Home: 0,
      End: cells.length - 1,
    }[event.key];
    if (next === undefined || index < 0 || event.ctrlKey || event.metaKey || event.altKey) return;
    event.preventDefault();
    const cell = cells[next];
    if (!cell) return;
    cells[index]!.tabIndex = -1;
    cell.tabIndex = 0;
    cell.focus({ preventScroll: true });
  });
}
/** Samples or pictures of which one is chosen. */
export function choiceGrid(
  doc: Document,
  label: string,
  columns: number,
  cells: readonly { label: string; checked: boolean; dress(cell: HTMLButtonElement): void; choose(): void }[],
): HTMLElement {
  const grid = doc.createElement("div");
  grid.className = "pg-choice-grid";
  grid.style.setProperty("--pg-columns", String(columns));
  grid.setAttribute("role", "radiogroup");
  grid.setAttribute("aria-label", label);
  for (const { label, checked, dress, choose } of cells) {
    const cell = iconButton(doc, label, [], choose);
    cell.setAttribute("role", "radio");
    cell.setAttribute("aria-checked", String(checked));
    dress(cell);
    grid.append(cell);
  }
  gridKeys(grid, columns);
  return grid;
}
