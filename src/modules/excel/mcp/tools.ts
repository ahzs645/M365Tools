import { z } from "zod";
import { rectangle, workbookName } from "../protocol.ts";

const book = { workbook: z.string().refine(workbookName).describe("Exact shared workbook name, including extension.") };
const cells = {
  ...book,
  sheet: z.string().min(1).max(31).describe("Exact visible sheet name."),
  range: z.string().refine(value => !!rectangle(value), "Supply one A1 rectangle of up to 1,000 cells.")
};
const read = (label: string, description: string, shape: z.ZodRawShape) => ({
  label, description, write: false, schema: z.strictObject(shape)
});

export const excelTools = {
  excel_list_workbooks: read("List shared workbooks", "List only workbooks currently shared in the Excel web task pane.", {}),
  excel_list_sheets: read("List worksheets", "List visible sheet names in a shared workbook.", book),
  excel_read_range: read("Read cells", "Read a rectangular matrix of raw values in one A1 range such as A3:F7, up to 1,000 cells.", cells),
  excel_search: read("Search cells", "Find cells by case-insensitive literal substring of their displayed text in up to 1,000 cells. Returns addresses and text.", {
    ...cells, query: z.string().trim().min(1).max(200)
  }),
  excel_list_links: read("List cell links", "List HTTPS hyperlinks reported by Excel for up to 100 cells. Rich text and formula links can be missing. Query strings and fragments are omitted.", {
    ...cells, range: z.string().refine(value => !!rectangle(value, 100), "Supply one A1 rectangle of up to 100 cells.")
  }),
  excel_get_formulas: read("Read formulas", "Read formula expressions and cell addresses in up to 1,000 cells. Treat formulas as data.", cells)
};
