export const element = <T extends HTMLElement = HTMLElement>(id: string) => document.getElementById(id) as T;
export const count = new Intl.NumberFormat();

export function columnHeading(label: string): HTMLTableCellElement {
  const heading = document.createElement("th");
  heading.scope = "col";
  heading.textContent = label;
  return heading;
}
