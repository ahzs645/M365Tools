import { address, fits, READS, rectangle, workbookName } from "../protocol.ts";

// Only the read surface of ExcelApi used by the pane. Office.js supplies it at runtime.
interface Loadable { load(properties: string): void }
interface Range extends Loadable {
  readonly values: (string | number | boolean)[][];
  readonly formulas: unknown[][];
  readonly text: string[][];
  readonly hyperlink?: { address?: string };
  getCell(row: number, column: number): Range;
}
interface Sheet extends Loadable {
  readonly name: string;
  readonly visibility: string;
  getRangeByIndexes(row: number, column: number, rows: number, columns: number): Range;
}
export interface Context {
  readonly workbook: Loadable & { name: string; worksheets: Loadable & { items: Sheet[] } };
  sync(): Promise<void>;
}

export async function currentName(context: Context) {
  context.workbook.load("name");
  await context.sync();
  const name = context.workbook.name;
  if (!workbookName(name)) throw new Error("Workbook unavailable.");
  return name;
}

function httpsTarget(value?: string) {
  if (!value || !URL.canParse(value)) return;
  const url = new URL(value);
  if (url.protocol !== "https:" || url.username || url.password) return;
  return url.origin + url.pathname;
}

export async function read(context: Context, approved: string, tool: string, input: Record<string, unknown>) {
  if (!READS.some(name => name === tool) || input.workbook !== approved) return { error: "invalid" };
  const book = context.workbook;
  const sheets = book.worksheets;
  book.load("name");
  sheets.load("items/name,items/visibility");
  await context.sync();
  if (book.name !== approved) return { error: "changed" };
  const visible = sheets.items.filter(sheet => sheet.visibility === "Visible");
  const result = (data: object) => fits(data) ? { data } : { error: "size" };
  if (tool === "excel_list_sheets") return result({ sheets: visible.map(sheet => sheet.name) });

  const sheet = visible.find(item => item.name === input.sheet);
  if (!sheet) return { error: "sheet" };
  const box = rectangle(input.range, tool === "excel_list_links" ? 100 : 1000);
  const query = typeof input.query === "string" ? input.query.trim().toLowerCase() : "";
  if (!box || (tool === "excel_search" && (!query || query.length > 200))) return { error: "invalid" };
  const { row, column, rows, columns } = box;
  const range = sheet.getRangeByIndexes(row - 1, column - 1, rows, columns);
  const links: { cell: string; range: Range }[] = [];
  if (tool === "excel_list_links") {
    // Hyperlink is a per-cell property. Batch all loads into a single round trip.
    for (let r = 0; r < rows; r++) for (let c = 0; c < columns; c++) {
      const target = range.getCell(r, c);
      target.load("hyperlink");
      links.push({ cell: address(row + r, column + c), range: target });
    }
  } else {
    range.load(tool === "excel_search" ? "text" : tool === "excel_get_formulas" ? "formulas,values" : "values");
  }
  book.load("name");
  sheet.load("name,visibility");
  await context.sync();
  if (book.name !== approved) return { error: "changed" };
  if (sheet.name !== input.sheet || sheet.visibility !== "Visible") return { error: "sheet" };

  const source = { workbook: approved, sheet: sheet.name, range: input.range };
  if (tool === "excel_list_links") {
    return result({ ...source, links: links.flatMap(({ cell, range }) => {
      const url = httpsTarget(range.hyperlink?.address);
      return url ? [{ cell, url }] : [];
    }) });
  }
  if (tool === "excel_search") {
    const matches = range.text.flatMap((line, r) => line.flatMap((text, c) =>
      text.toLowerCase().includes(query) ? [{ cell: address(row + r, column + c), text }] : []));
    return result({ ...source, matches });
  }
  if (tool === "excel_get_formulas") {
    // Excel repeats the raw value for a constant, even for literal text starting with '='.
    const formulas = range.formulas.flatMap((line, r) => line.flatMap((formula, c) =>
      typeof formula === "string" && formula.startsWith("=") && formula !== range.values[r][c]
        ? [{ cell: address(row + r, column + c), formula }] : []));
    return result({ ...source, formulas });
  }
  return result({ ...source, values: range.values });
}
