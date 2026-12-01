/**
 * Saved chat extractions in chrome.storage.local (keys unchanged from Teams
 * Chat Exporter; the chat viewer reads the same keys).
 *
 * savedExtractions:     { "[<locale time>] <chat name>": messages[] }  (key format read by older exports)
 * savedExtractionsMeta: { <same key>: { name, source: 'extract', savedAt } }
 * teamsChatData:        the latest extraction only (fallback for the viewer)
 */
import {
  LATEST_EXTRACTION_KEY,
  SAVED_EXTRACTIONS_KEY,
  SAVED_EXTRACTIONS_META_KEY,
  type ChatExtraction,
  type ChatMessage,
  type SavedExtractionMeta
} from "../protocol.ts";

export interface SavedExtractions {
  savedExtractions: Record<string, ChatMessage[]>;
  savedExtractionsMeta: Record<string, SavedExtractionMeta>;
}

export async function readSavedExtractions(): Promise<SavedExtractions> {
  const result = await chrome.storage.local.get([SAVED_EXTRACTIONS_KEY, SAVED_EXTRACTIONS_META_KEY]);
  return {
    savedExtractions: { ...(result[SAVED_EXTRACTIONS_KEY] || {}) },
    savedExtractionsMeta: { ...(result[SAVED_EXTRACTIONS_META_KEY] || {}) }
  };
}

/** Stores each conversation of `data` under a new key and returns the keys. */
export async function storeExtraction(data: ChatExtraction | null | undefined): Promise<string[]> {
  const { savedExtractions, savedExtractionsMeta } = await readSavedExtractions();
  const now = new Date();
  const stamp = now.toLocaleString();
  const keys: string[] = [];

  for (const [conversationName, messages] of Object.entries(data || {})) {
    let key = `[${stamp}] ${conversationName}`;
    for (let n = 2; key in savedExtractions; n += 1) {
      key = `[${stamp} #${n}] ${conversationName}`;
    }
    savedExtractions[key] = messages;
    savedExtractionsMeta[key] = { name: conversationName, source: "extract", savedAt: now.toISOString() };
    keys.push(key);
  }

  await chrome.storage.local.set({
    [LATEST_EXTRACTION_KEY]: data || {},
    [SAVED_EXTRACTIONS_KEY]: savedExtractions,
    [SAVED_EXTRACTIONS_META_KEY]: savedExtractionsMeta
  });
  return keys;
}
