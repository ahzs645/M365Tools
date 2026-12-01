/**
 * Direct Download Module
 * Downloads video via SharePoint Drive API @content.downloadUrl.
 * Works when user has download permission on the file.
 * Fastest approach - instant download of the original MP4.
 * Port of TeamsChatExport/videoDownload/directDownload.js.
 */
import type { VideoDownloadResult, VideoDriveItem, VideoProgressCallback } from "../types.ts";

type Json = Record<string, unknown>;

(() => {
  const MODULE_NAME = "directDownload";

  /**
   * Check if direct download is available.
   * Reads drive item data captured by transcriptAPIFetcher.
   */
  const isAvailable = (): boolean => {
    const div = document.getElementById("video-drive-data");
    if (!div) return false;
    try {
      const data = JSON.parse(div.getAttribute("data-drive-item") || "{}") as VideoDriveItem;
      return !!(data.driveId && data.itemId && data.apiBase);
    } catch {
      return false;
    }
  };

  /**
   * Get the drive item metadata from the hidden div.
   */
  const getDriveItem = (): VideoDriveItem | null => {
    const div = document.getElementById("video-drive-data");
    if (!div) return null;
    try {
      const data = JSON.parse(div.getAttribute("data-drive-item") || "{}") as VideoDriveItem;
      if (data.driveId && data.itemId) return data;
    } catch {
      /* ignore */
    }
    return null;
  };

  /**
   * Get a SharePoint token for the given host.
   */
  const getToken = (host: string | undefined): string | null => {
    const tokens = window.__sharePointTokens || {};
    const entry = tokens[host as string];
    if (entry && entry.token && Date.now() - entry.capturedAt < 30 * 60 * 1000) {
      return entry.token;
    }
    return null;
  };

  /**
   * Attempt direct download. Returns a result object.
   */
  const download = async (onProgress?: VideoProgressCallback): Promise<VideoDownloadResult> => {
    const driveItem = getDriveItem();
    if (!driveItem || !driveItem.apiBase) {
      return { success: false, error: "No drive item data available" };
    }

    const token = getToken(driveItem.host);
    if (!token) {
      return { success: false, error: "No auth token available" };
    }

    if (onProgress) onProgress({ stage: "fetching", message: "Getting download URL..." });

    try {
      const resp = await fetch(driveItem.apiBase, {
        headers: { Authorization: token, Accept: "application/json" }
      });

      if (!resp.ok) {
        if (resp.status === 403) {
          return { success: false, error: "Access denied - you may not have download permission" };
        }
        return { success: false, error: `API returned ${resp.status}` };
      }

      const data = (await resp.json()) as Json;
      const downloadUrl = data["@content.downloadUrl"] as string | undefined;

      if (!downloadUrl) {
        return { success: false, error: "No download URL in API response" };
      }

      const fileName = (data.name as string) || "recording.mp4";
      const fileSize = (data.size as number) || 0;

      if (onProgress)
        onProgress({
          stage: "downloading",
          message: `Downloading ${fileName} (${Math.round(fileSize / 1024 / 1024)}MB)...`,
          fileName,
          fileSize
        });

      // Trigger browser-native download
      window.open(downloadUrl, "_blank");

      return { success: true, downloadUrl, fileName, fileSize };
    } catch (err) {
      return { success: false, error: (err as Error).message };
    }
  };

  /**
   * Get the download URL without triggering download.
   * Used by the popup to open via chrome.tabs.create.
   */
  const getDownloadUrl = async (): Promise<{ downloadUrl: string | null; fileName?: string; fileSize?: number } | null> => {
    const driveItem = getDriveItem();
    if (!driveItem || !driveItem.apiBase) return null;

    const token = getToken(driveItem.host);
    if (!token) return null;

    try {
      const resp = await fetch(driveItem.apiBase, {
        headers: { Authorization: token, Accept: "application/json" }
      });
      if (!resp.ok) return null;
      const data = (await resp.json()) as Json;
      return {
        downloadUrl: (data["@content.downloadUrl"] as string) || null,
        fileName: data.name as string | undefined,
        fileSize: data.size as number | undefined
      };
    } catch {
      return null;
    }
  };

  // Expose module
  window.__videoDownloadModules = window.__videoDownloadModules || {};
  window.__videoDownloadModules[MODULE_NAME] = {
    name: MODULE_NAME,
    label: "Direct Download",
    description: "Download original MP4 via SharePoint API (requires download permission)",
    isAvailable,
    download,
    getDownloadUrl
  };

  console.log("[Teams Chat Exporter] Video download module loaded: directDownload");
})();
