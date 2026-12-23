// Closed action vocabulary. No raw debugger commands, browser shortcuts or clipboard.
export const keys = ["Enter", "Escape", "Tab", "Backspace", "Delete", "Home", "End",
  "ArrowLeft", "ArrowUp", "ArrowRight", "ArrowDown", "PageUp", "PageDown", "Shift+Tab", "Ctrl+a", "Ctrl+f"] as const;
export const pointerActions = ["click", "doubleClick", "rightClick", "move"] as const;
export const printable = /^[ -~]{1,120}$/;

export type DesktopAction =
  | { kind: typeof pointerActions[number]; x: number; y: number }
  | { kind: "drag"; x: number; y: number; toX: number; toY: number }
  | { kind: "scroll"; x: number; y: number; deltaY: number }
  | { kind: "type"; text: string }
  | { kind: "key"; key: typeof keys[number] };

export function validAction(value: unknown): value is DesktopAction {
  if (!value || typeof value !== "object") return false;
  const a = value as Record<string, unknown>;
  if (a.kind === "type") return typeof a.text === "string" && printable.test(a.text);
  if (a.kind === "key") return keys.some(key => key === a.key);
  const unit = (v: unknown) => typeof v === "number" && v >= 0 && v <= 1;
  if (!unit(a.x) || !unit(a.y)) return false;
  if (a.kind === "drag") return unit(a.toX) && unit(a.toY);
  if (a.kind === "scroll") return typeof a.deltaY === "number" && Number.isInteger(a.deltaY) && Math.abs(a.deltaY) <= 1000;
  return pointerActions.some(kind => kind === a.kind);
}
