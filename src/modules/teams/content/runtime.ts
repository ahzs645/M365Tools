/** Content script → background messaging (always enveloped). */
import type { ModuleMessage } from "../../../core/messages.ts";

/**
 * Sends to the background like `chrome.runtime.sendMessage(message, callback)`
 * with the callback ignoring `lastError`: resolves `undefined` when nobody
 * answers or the extension context is gone. Never rejects.
 */
export function sendQuiet<T>(message: ModuleMessage): Promise<T | undefined> {
  return new Promise((resolve) => {
    try {
      chrome.runtime.sendMessage(message, (response: T) => {
        resolve(chrome.runtime.lastError ? undefined : response);
      });
    } catch {
      resolve(undefined);
    }
  });
}

/** Fire-and-forget broadcast (e.g. progress for extension pages). */
export function broadcast(message: ModuleMessage): void {
  void sendQuiet(message);
}
