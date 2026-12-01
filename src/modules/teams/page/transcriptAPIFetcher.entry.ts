/**
 * Transcript API Fetcher
 * Passively intercepts readcollabobject responses via Response.prototype.json
 * to extract transcript metadata and URLs from Teams meeting recap data.
 *
 * Teams caches a reference to native window.fetch at bundle load time,
 * so patching window.fetch won't catch these calls. However, patching
 * Response.prototype.json works because Teams still has to read the response
 * body, and prototype methods can't be pre-cached.
 *
 * SharePoint auth tokens are captured by chrome.webRequest in the background
 * and forwarded here via CustomEvent from the content script.
 *
 * Collected data is exposed on window.__transcriptAPIData and via a hidden
 * DOM element for the content script to read.
 * Port of TeamsChatExport/transcriptAPIFetcher.js.
 */
import type { CapturedTranscriptContent, TranscriptAPIEntry, TranscriptAPIResource } from "./types.ts";

type Json = Record<string, unknown>;
const isObj = (v: unknown): v is Json => !!v && typeof v === "object";
const str = (v: unknown): string => (v as string) || "";

(() => {
  const ResponseProto = Response.prototype as Response & { __teamsChatExporterPatched?: boolean };
  if (ResponseProto.__teamsChatExporterPatched) return;
  ResponseProto.__teamsChatExporterPatched = true;

  const origJson = Response.prototype.json;
  const origText = Response.prototype.text;
  const HIDDEN_DIV_ID = "transcript-api-data";

  // === Capture AES decryption key+IV for video segment decryption ===
  // The Stream player uses crypto.subtle.decrypt(AES-CBC) to decrypt segments.
  // We capture the CryptoKey object + algorithm so we can decrypt segments ourselves
  // without needing video playback.
  window.__videoCryptoCapture = window.__videoCryptoCapture || { key: null, algo: null, ready: false };

  const CRYPTO_DIV_ID = "video-crypto-data";
  const updateCryptoDiv = (): void => {
    let div = document.getElementById(CRYPTO_DIV_ID);
    if (!div) {
      div = document.createElement("div");
      div.id = CRYPTO_DIV_ID;
      div.style.display = "none";
      document.body.appendChild(div);
    }
    div.setAttribute("data-ready", window.__videoCryptoCapture!.ready ? "1" : "0");
    div.setAttribute("data-updated", Date.now().toString());
  };

  const subtle = crypto.subtle as (SubtleCrypto & { __teamsChatExporterHooked?: boolean }) | undefined;
  if (subtle && !subtle.__teamsChatExporterHooked) {
    subtle.__teamsChatExporterHooked = true;
    const origDecrypt = subtle.decrypt.bind(subtle);

    subtle.decrypt = function (algo: AlgorithmIdentifier | RsaOaepParams | AesCtrParams | AesCbcParams | AesGcmParams, key: CryptoKey, data: BufferSource) {
      const a = algo as AesCbcParams;
      if (!window.__videoCryptoCapture!.ready && a?.name === "AES-CBC") {
        window.__videoCryptoCapture = { key, algo: { ...a }, ready: true };
        // Store a copy of the IV as it may be reused
        if (a.iv) {
          window.__videoCryptoCapture.iv = new Uint8Array(a.iv as ArrayBuffer).slice();
        }
        updateCryptoDiv();
        console.log("[Teams Chat Exporter] Captured AES-CBC decryption key + IV for video segments");
      }
      return origDecrypt(algo, key, data);
    };
  }

  // Store all captured transcript metadata keyed by thread+calendarEvent
  window.__transcriptAPIData = {};

  // Store captured SharePoint auth tokens
  window.__sharePointTokens = {};

  const updateHiddenDiv = (): void => {
    let div = document.getElementById(HIDDEN_DIV_ID);
    if (!div) {
      div = document.createElement("div");
      div.id = HIDDEN_DIV_ID;
      div.style.display = "none";
      document.body.appendChild(div);
    }
    div.setAttribute("data-transcript-api", JSON.stringify(window.__transcriptAPIData));
    div.setAttribute("data-sp-tokens", JSON.stringify(window.__sharePointTokens));
    div.setAttribute("data-updated", Date.now().toString());
  };

  /**
   * Extract transcript metadata from a readcollabobject response.
   */
  const extractFromCollabObject = (url: string, data: unknown): void => {
    if (!isObj(data) || !data.resources) return;

    // Parse the URL to get calendarEventId and threadId
    // Format: /readcollabobject/V2/{organizerId}@{tenantId}/{calendarEventId}/{threadId}
    const urlParts = url.split("/");
    const collabIdx = urlParts.findIndex((p) => p === "readcollabobject");
    let calendarEventId = "";
    let urlThreadId = "";
    if (collabIdx >= 0) {
      calendarEventId = urlParts[collabIdx + 3] || "";
      urlThreadId = urlParts[collabIdx + 4] || "";
    }

    const key = calendarEventId || urlThreadId || `collab-${Date.now()}`;

    const entry: TranscriptAPIEntry = {
      calendarEventId,
      threadId: urlThreadId,
      capturedAt: new Date().toISOString(),
      resources: {}
    };

    for (const resource of data.resources as Json[]) {
      const type = str(resource.type || resource.resourceType);
      const metadata = (resource.metadata || {}) as Json;
      const location = str(resource.location);

      if (type.toLowerCase().includes("transcript")) {
        entry.resources[type] = {
          location,
          callId: str(metadata.callId),
          startTime: str(metadata.startTime),
          endTime: str(metadata.endTime),
          organizerId: str(metadata.organizerId),
          threadId: (metadata.threadId as string) || urlThreadId,
          transcriptId: str(metadata.transcriptId),
          itemId: str(metadata.itemId),
          driveId: str(metadata.driveId)
        } satisfies TranscriptAPIResource;
      }

      // Also capture recording metadata for context
      if (type.toLowerCase().includes("recording") || type.toLowerCase().includes("video")) {
        entry.resources[type] = {
          location,
          startTime: str(metadata.startTime),
          endTime: str(metadata.endTime),
          duration: str(metadata.duration)
        };
      }
    }

    // Only store if we found transcript data
    if (Object.keys(entry.resources).length > 0) {
      window.__transcriptAPIData![key] = entry;
      updateHiddenDiv();
      console.log(`[Teams Chat Exporter] Captured transcript metadata for ${key}:`, Object.keys(entry.resources).join(", "));
    }
  };

  // Store transcript content captured directly from cdnmedia/transcripts responses
  window.__capturedTranscriptContent = window.__capturedTranscriptContent || {};
  const captured = (): Record<string, CapturedTranscriptContent> => window.__capturedTranscriptContent!;

  const TRANSCRIPT_DATA_DIV_ID = "captured-transcript-content";

  const updateTranscriptContentDiv = (): void => {
    let div = document.getElementById(TRANSCRIPT_DATA_DIV_ID);
    if (!div) {
      div = document.createElement("div");
      div.id = TRANSCRIPT_DATA_DIV_ID;
      div.style.display = "none";
      document.body.appendChild(div);
    }
    div.setAttribute("data-transcripts", JSON.stringify(window.__capturedTranscriptContent));
    div.setAttribute("data-updated", Date.now().toString());
  };

  // === Video Drive Item Capture ===
  // Captures driveId and itemId from v2.1/drives/.../items/... API calls
  // so we can later request @content.downloadUrl for direct video download.
  window.__videoDriveItem = window.__videoDriveItem || {};
  const VIDEO_DRIVE_DIV_ID = "video-drive-data";

  const updateVideoDriveDiv = (): void => {
    let div = document.getElementById(VIDEO_DRIVE_DIV_ID);
    if (!div) {
      div = document.createElement("div");
      div.id = VIDEO_DRIVE_DIV_ID;
      div.style.display = "none";
      document.body.appendChild(div);
    }
    div.setAttribute("data-drive-item", JSON.stringify(window.__videoDriveItem));
    div.setAttribute("data-updated", Date.now().toString());
  };

  const captureDriveItem = (url: string, responseData: unknown): void => {
    const match = url.match(/\/v2\.1\/drives\/([^/?]+)\/items\/([^/?]+)/);
    if (!match) return;
    const rd = responseData as Json | null | undefined;
    const driveId = match[1];
    const itemId = match[2];
    const siteMatch = url.match(/^https?:\/\/[^/]+(\/personal\/[^/]+|\/sites\/[^/]+)/);
    const siteBase = siteMatch ? siteMatch[1] : "";
    const host = (() => {
      try {
        return new URL(url).hostname;
      } catch {
        return "";
      }
    })();
    const apiBase = `https://${host}${siteBase}/_api/v2.1/drives/${driveId}/items/${itemId}`;

    window.__videoDriveItem = {
      driveId,
      itemId,
      siteBase,
      host,
      capturedAt: Date.now(),
      apiBase,
      // If the response already has @content.downloadUrl, capture it
      downloadUrl: (rd?.["@content.downloadUrl"] as string) || null,
      fileName: (rd?.name as string) || null,
      fileSize: (rd?.size as number) || null
    };
    updateVideoDriveDiv();
    console.log(`[Teams Chat Exporter] Captured drive item: ${itemId} (${rd?.name || "unknown"})`);

    // If we don't have the download URL yet, fetch it
    if (!window.__videoDriveItem.downloadUrl) {
      const token = window.__sharePointTokens?.[host]?.token;
      if (token) {
        fetch(apiBase, {
          headers: { Authorization: token, Accept: "application/json" }
        })
          .then((r) => r.json())
          .then((data: Json) => {
            if (data["@content.downloadUrl"]) {
              const item = window.__videoDriveItem!;
              item.downloadUrl = data["@content.downloadUrl"] as string;
              item.fileName = (data.name as string) || item.fileName;
              item.fileSize = (data.size as number) || item.fileSize;
              updateVideoDriveDiv();
              console.log(`[Teams Chat Exporter] Got download URL for ${data.name} (${Math.round(((data.size as number) || 0) / 1024 / 1024)}MB)`);
            }
          })
          .catch(() => {});
      }
    }
  };

  // Patch Response.prototype.json to intercept readcollabobject, cdnmedia/transcripts, and drive items
  Response.prototype.json = function (this: Response): Promise<unknown> {
    const responseUrl = this.url || "";

    // Capture drive item IDs for direct video download
    if (responseUrl.includes("/v2.1/drives/") && responseUrl.includes("/items/")) {
      const cloned2 = this.clone();
      origJson
        .call(cloned2)
        .then((data) => {
          try {
            captureDriveItem(responseUrl, data);
          } catch {
            /* ignore */
          }
        })
        .catch(() => {
          captureDriveItem(responseUrl, null);
        });
    }

    if (responseUrl.includes("readcollabobject")) {
      const cloned = this.clone();
      origJson
        .call(cloned)
        .then((data) => {
          try {
            extractFromCollabObject(responseUrl, data);
          } catch (e) {
            console.error("[Teams Chat Exporter] Error extracting collab data:", e);
          }
        })
        .catch(() => {});
    }

    // Intercept Stream player's transcript fetch (cdnmedia/transcripts)
    if (responseUrl.includes("cdnmedia/transcripts") || responseUrl.includes("/transcripts")) {
      const cloned = this.clone();
      origJson
        .call(cloned)
        .then((raw: unknown) => {
          try {
            const data = raw as Json | unknown[] | null;
            if (data && (Array.isArray(data) || data.entries || data.captions || data.value)) {
              const entries = (Array.isArray(data) ? data : data.entries || data.captions || data.value || []) as unknown[];
              if (entries.length > 0) {
                const key = `stream-${Date.now()}`;
                captured()[key] = {
                  entries,
                  capturedAt: new Date().toISOString(),
                  source: "cdnmedia",
                  entryCount: entries.length,
                  url: responseUrl.split("?")[0]
                };
                updateTranscriptContentDiv();
                console.log(`[Teams Chat Exporter] Captured ${entries.length} transcript entries from cdnmedia/transcripts`);
              }
            }
          } catch (e) {
            console.error("[Teams Chat Exporter] Error capturing transcript content:", e);
          }
        })
        .catch(() => {});
    }

    return origJson.call(this);
  };

  // Also patch Response.prototype.text to catch transcript responses read as text (e.g. VTT)
  Response.prototype.text = function (this: Response): Promise<string> {
    const responseUrl = this.url || "";

    if (responseUrl.includes("cdnmedia/transcripts") || responseUrl.includes("/transcripts")) {
      const cloned = this.clone();
      origText
        .call(cloned)
        .then((text) => {
          try {
            if (!text || text.length < 10) return;

            let entries: unknown[] = [];
            // Try parsing as JSON first
            if (text.startsWith("{") || text.startsWith("[")) {
              try {
                const data = JSON.parse(text) as Json | unknown[];
                entries = (Array.isArray(data) ? data : data.entries || data.captions || data.value || []) as unknown[];
              } catch {
                /* ignore */
              }
            }

            // If we got entries from JSON, or if it's VTT format, store it
            const key = `stream-${Date.now()}`;
            if (entries.length > 0) {
              captured()[key] = {
                entries,
                capturedAt: new Date().toISOString(),
                source: "cdnmedia-json",
                entryCount: entries.length,
                url: responseUrl.split("?")[0]
              };
            } else if (text.startsWith("WEBVTT")) {
              captured()[key] = {
                rawVtt: text,
                capturedAt: new Date().toISOString(),
                source: "cdnmedia-vtt",
                entryCount: (text.match(/-->/g) || []).length,
                url: responseUrl.split("?")[0]
              };
            }

            if (captured()[key]) {
              updateTranscriptContentDiv();
              console.log(
                `[Teams Chat Exporter] Captured transcript via .text() (${captured()[key].source}, ${captured()[key].entryCount} entries)`
              );
            }
          } catch (e) {
            console.error("[Teams Chat Exporter] Error capturing transcript text:", e);
          }
        })
        .catch(() => {});
    }

    return origText.call(this);
  };

  // === Receive SharePoint tokens from the background via content script ===
  // The background captures Authorization headers via chrome.webRequest
  // and forwards them here through a CustomEvent dispatched by the content script.
  document.addEventListener("teamsSharePointToken", (e) => {
    const { host, token, capturedAt } = ((e as CustomEvent).detail || {}) as { host?: string; token?: string; capturedAt?: number };
    if (host && token) {
      window.__sharePointTokens![host] = {
        token,
        capturedAt: capturedAt || Date.now(),
        host
      };
      updateHiddenDiv();
      console.log(`[Teams Chat Exporter] Received SharePoint token for ${host} (via webRequest)`);
    }
  });

  // === Fresh video download URL request ===
  // Content script dispatches 'tceRequestFreshVideoUrl', page world fetches and replies.
  document.addEventListener("tceRequestFreshVideoUrl", async () => {
    const driveItem = window.__videoDriveItem;
    if (!driveItem || !driveItem.apiBase) {
      document.dispatchEvent(
        new CustomEvent("tceFreshVideoUrlReady", {
          detail: { error: "No drive item data available" }
        })
      );
      return;
    }

    const token = window.__sharePointTokens?.[driveItem.host as string]?.token;
    if (!token) {
      document.dispatchEvent(
        new CustomEvent("tceFreshVideoUrlReady", {
          detail: { error: "No auth token available" }
        })
      );
      return;
    }

    try {
      const resp = await fetch(driveItem.apiBase, {
        headers: { Authorization: token, Accept: "application/json" }
      });
      if (!resp.ok) {
        document.dispatchEvent(
          new CustomEvent("tceFreshVideoUrlReady", {
            detail: { error: `API returned ${resp.status}` }
          })
        );
        return;
      }
      const data = (await resp.json()) as Json;
      const downloadUrl = data["@content.downloadUrl"] as string | undefined;
      if (downloadUrl) {
        // Also update the cached data
        driveItem.downloadUrl = downloadUrl;
        driveItem.fileName = (data.name as string) || driveItem.fileName;
        driveItem.fileSize = (data.size as number) || driveItem.fileSize;
        updateVideoDriveDiv();

        document.dispatchEvent(
          new CustomEvent("tceFreshVideoUrlReady", {
            detail: {
              downloadUrl,
              fileName: data.name,
              fileSize: data.size
            }
          })
        );
        console.log(`[Teams Chat Exporter] Fresh download URL obtained for ${data.name}`);
      } else {
        document.dispatchEvent(
          new CustomEvent("tceFreshVideoUrlReady", {
            detail: { error: "No download URL in API response" }
          })
        );
      }
    } catch (e) {
      document.dispatchEvent(
        new CustomEvent("tceFreshVideoUrlReady", {
          detail: { error: (e as Error).message }
        })
      );
    }
  });

  console.log("[Teams Chat Exporter] API fetcher initialized (Response.prototype.json + webRequest token relay)");
})();
