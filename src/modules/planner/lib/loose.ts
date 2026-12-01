/**
 * Helpers for Microsoft payloads whose field names vary (PascalCase Substrate,
 * camelCase Graph/PSS, DOM-scraped objects).
 */

export type Json = Record<string, unknown>;

export function isObject(value: unknown): value is Json {
  return !!value && typeof value === "object" && !Array.isArray(value);
}

export function asObject(value: unknown): Json {
  return isObject(value) ? value : {};
}

/** First truthy `obj[key]`, like `obj.A || obj.B || …` (undefined when none is truthy). */
export function first(obj: Json, ...keys: string[]): unknown {
  for (const key of keys) {
    if (obj[key]) return obj[key];
  }
  return undefined;
}

/** `first(...)` as a string, or undefined. */
export function firstString(obj: Json, ...keys: string[]): string | undefined {
  const value = first(obj, ...keys);
  return value === undefined ? undefined : String(value);
}

/** `rows.value`, `rows.Value` or `rows` itself when it is an array. */
export function rowsOf(data: unknown, ...keys: string[]): Json[] {
  if (Array.isArray(data)) return data as Json[];
  if (isObject(data)) {
    for (const key of keys.length ? keys : ["value"]) {
      if (Array.isArray(data[key])) return data[key] as Json[];
    }
  }
  return [];
}

export function errorMessage(error: unknown): string {
  return error instanceof Error ? error.message : String(error);
}
