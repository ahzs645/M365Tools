import { isObject, type Json } from "./loose.ts";

/** Read Microsoft collection pages without sending credentials to a different endpoint. */
export async function readCollection(
  endpoint: string, request: (url: string) => Promise<Response>, offset = 0, limit = Infinity
): Promise<{ rows: Json[]; nextOffset: number | null }> {
  const base = new URL(endpoint);
  const seen = new Set<string>();
  const rows: Json[] = [];
  let skipped = 0;
  let url: URL | null = base;
  while (url) {
    if (url.origin !== base.origin || url.pathname !== base.pathname || url.username || url.password || seen.has(url.href)) {
      throw new Error("Microsoft returned an unexpected continuation link.");
    }
    seen.add(url.href);
    const response = await request(url.href);
    if (!response.ok) throw new Error(`Microsoft returned HTTP ${response.status} while reading the collection.`);
    const page = await response.json();
    const items = page?.value ?? page?.Value;
    if (!Array.isArray(items)) throw new Error("Microsoft returned an unreadable collection.");
    for (const row of items) {
      if (!isObject(row)) throw new Error("Microsoft returned an invalid collection entry.");
      if (skipped < offset) skipped++;
      else if (rows.length < limit) rows.push(row);
      else return { rows, nextOffset: offset + rows.length };
    }
    const next = page["@odata.nextLink"] ?? page.NextLink ?? page.nextLink;
    url = next ? new URL(next, url.href) : null;
    if (url && rows.length === limit) return { rows, nextOffset: offset + rows.length };
  }
  return { rows, nextOffset: null };
}
