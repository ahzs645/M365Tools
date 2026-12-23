export const PORT = "m365-excel-v1";
export const ORIGIN = "https://localhost:3443";
export const PANE = "/m365-excel/taskpane.html";
export const MAX_BYTES = 256 * 1024;
export const READS = ["excel_list_sheets", "excel_read_range", "excel_search", "excel_list_links", "excel_get_formulas"] as const;
export type Read = typeof READS[number];

export const errors = {
  changed: "Workbook changed. Reopen the add-in and share again.",
  sheet: "Choose an exact visible sheet name from excel_list_sheets.",
  invalid: "Invalid Excel read request.",
  size: "Excel result exceeds the limit. Request a smaller range.",
  unavailable: "Excel could not read this range. Check workbook access and add-in policy."
};

export function workbookName(value: unknown): value is string {
  return typeof value === "string" && value.length > 0 && value.length <= 255 && !/[\x00-\x1f/\\]/.test(value);
}

// Never forward free-form Excel references, names, unions or other worksheets.
function cell(input: string) {
  const match = /^([a-z]{1,3})([1-9]\d{0,6})$/i.exec(input);
  if (!match) return;
  let column = 0;
  for (const letter of match[1].toUpperCase()) column = column * 26 + letter.charCodeAt(0) - 64;
  const row = Number(match[2]);
  if (column <= 16384 && row <= 1048576) return { row, column };
}

export function rectangle(value: unknown, limit = 1000) {
  if (typeof value !== "string" || value.length > 21) return;
  const parts = value.split(":");
  if (parts.length > 2) return;
  const from = cell(parts[0]);
  const to = cell(parts[1] ?? parts[0]);
  if (!from || !to) return;
  const rows = to.row - from.row + 1;
  const columns = to.column - from.column + 1;
  if (rows > 0 && columns > 0 && rows * columns <= limit) return { ...from, rows, columns };
}

export function address(row: number, column: number) {
  let letters = "";
  while (column) {
    column--;
    letters = String.fromCharCode(65 + column % 26) + letters;
    column = Math.floor(column / 26);
  }
  return letters + row;
}

export function fits(data: unknown) {
  return !!data && typeof data === "object" && !Array.isArray(data)
    && new TextEncoder().encode(JSON.stringify(data)).length <= MAX_BYTES;
}
