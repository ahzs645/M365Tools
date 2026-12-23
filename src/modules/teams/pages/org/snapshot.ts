import { directoryOrder, type Profile } from "./directory.ts";

export type DirectorySource = { type: "csv"; name: string } | { type: "graph"; tenantId: string };
export interface Snapshot {
  id: string;
  source: DirectorySource;
  savedAt: string;
  count: number;
}

type StoredSnapshot = Snapshot & { slot: number };
export const DIRECTORY_CHANGED = "m365-tools-directory-changed";
const dbName = "m365-tools-org-directory";
let opening: Promise<IDBDatabase> | undefined;

function database(): Promise<IDBDatabase> {
  if (!opening) {
    opening = new Promise<IDBDatabase>((resolve, reject) => {
      const request = indexedDB.open(dbName, 1);
      request.onupgradeneeded = () => {
        request.result.createObjectStore("metadata");
        request.result.createObjectStore("pages");
      };
      request.onsuccess = () => {
        const db = request.result;
        db.onversionchange = () => { db.close(); opening = undefined; };
        resolve(db);
      };
      request.onerror = () => reject(request.error);
    }).catch(error => { opening = undefined; throw error; });
  }
  return opening;
}

function requestResult<T>(request: IDBRequest<T>): Promise<T> {
  return new Promise((resolve, reject) => {
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
}

async function transaction<T>(mode: IDBTransactionMode, operation: (metadata: IDBObjectStore, pages: IDBObjectStore) => Promise<T>): Promise<T> {
  const db = await database();
  const tx = db.transaction(["metadata", "pages"], mode);
  const done = new Promise<void>((resolve, reject) => {
    tx.oncomplete = () => resolve();
    tx.onabort = () => reject(tx.error ?? new Error("The directory storage operation was interrupted."));
  });
  // Observe both failures even when a request and its transaction abort together.
  const [value] = await Promise.all([operation(tx.objectStore("metadata"), tx.objectStore("pages")), done]);
  return value;
}

const slotRange = (slot: number) => IDBKeyRange.bound([slot, 0], [slot, Number.MAX_SAFE_INTEGER]);
const storedSnapshot = (metadata: IDBObjectStore): Promise<StoredSnapshot | undefined> => requestResult(metadata.get("active"));
const publicSnapshot = ({ id, source, savedAt, count }: StoredSnapshot): Snapshot => ({ id, source, savedAt, count });

function slotProfiles(pages: IDBObjectStore, slot: number): Promise<Profile[]> {
  return new Promise((resolve, reject) => {
    const profiles: Profile[] = [];
    const request = pages.openCursor(slotRange(slot));
    request.onerror = () => reject(request.error);
    request.onsuccess = () => {
      const cursor = request.result;
      if (!cursor) {
        resolve(profiles);
        return;
      }
      profiles.push(...cursor.value as Profile[]);
      cursor.continue();
    };
  });
}

function notifyChanged(): void {
  const channel = new BroadcastChannel(DIRECTORY_CHANGED);
  channel.postMessage(null);
  channel.close();
}

export function getSnapshot(): Promise<Snapshot | null> {
  return transaction("readonly", async metadata => {
    const active = await storedSnapshot(metadata);
    return active ? publicSnapshot(active) : null;
  });
}

export async function readSnapshot(id?: string): Promise<{ snapshot: Snapshot; profiles: Profile[] } | null> {
  const result = await transaction("readonly", async (metadata, pages) => {
    const active = await storedSnapshot(metadata);
    if (!active || (id && active.id !== id)) return null;
    return { snapshot: publicSnapshot(active), profiles: await slotProfiles(pages, active.slot) };
  });
  result?.profiles.sort((a, b) => directoryOrder.compare(a.name, b.name));
  return result;
}

export async function replaceSnapshot(source: DirectorySource, batches: Iterable<Profile[]> | AsyncIterable<Profile[]>): Promise<Snapshot> {
  const result = await navigator.locks.request(dbName, { ifAvailable: true }, async lock => {
    if (!lock) throw new Error("A directory import or sync is already running. Try again when it finishes.");
    const slot = await transaction("readwrite", async (metadata, pages) => {
      const active = await storedSnapshot(metadata);
      const next = active?.slot === 0 ? 1 : 0;
      await requestResult(pages.delete(slotRange(next)));
      return next;
    });
    let index = 0;
    let count = 0;
    try {
      for await (const batch of batches) {
        await transaction("readwrite", async (_metadata, pages) => {
          await requestResult(pages.put(batch, [slot, index]));
        });
        index++;
        count += batch.length;
      }
      const snapshot: StoredSnapshot = { id: crypto.randomUUID(), source, savedAt: new Date().toISOString(), count, slot };
      await transaction("readwrite", async (metadata, pages) => {
        await Promise.all([requestResult(metadata.put(snapshot, "active")), requestResult(pages.delete(slotRange(1 - slot)))]);
      });
      return publicSnapshot(snapshot);
    } catch (error) {
      await transaction("readwrite", async (_metadata, pages) => { await requestResult(pages.delete(slotRange(slot))); }).catch(() => {});
      throw error;
    }
  });
  notifyChanged();
  return result;
}

export async function clearSnapshot(): Promise<void> {
  await navigator.locks.request(dbName, { ifAvailable: true }, async lock => {
    if (!lock) throw new Error("A directory import or sync is already running. Try again when it finishes.");
    await transaction("readwrite", async (metadata, pages) => {
      await Promise.all([requestResult(metadata.clear()), requestResult(pages.clear())]);
    });
  });
  notifyChanged();
}

export function* csvBatches(profiles: Profile[]): Generator<Profile[]> {
  for (let start = 0; start < profiles.length; start += 1_000) yield profiles.slice(start, start + 1_000);
}
