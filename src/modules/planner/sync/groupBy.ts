/**
 * `Map.groupBy` (ES2024). The project's TypeScript lib stops at ES2023, so this
 * types the built-in; Chrome 117+ and Node 21+ provide it at runtime.
 */
type GroupBy = <K, T>(items: Iterable<T>, key: (item: T, index: number) => K) => Map<K, T[]>;

export function groupBy<K, T>(items: Iterable<T>, key: (item: T, index: number) => K): Map<K, T[]> {
  return (Map as unknown as { groupBy: GroupBy }).groupBy(items, key);
}
