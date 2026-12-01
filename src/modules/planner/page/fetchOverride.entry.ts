/**
 * Fetch Override for Planner Exporter
 * Intercepts fetch calls to capture API tokens from request headers
 * Supports both Graph API and PSS (Project Scheduling Service) API
 * This is critical because MSAL now encrypts tokens in localStorage
 *
 * Page world; injected by the Planner content script with `<script src>`.
 */
import { pageGlobals as w } from "../lib/pageGlobals.ts";

// Store captured tokens
w.__plannerGraphToken = null;
w.__plannerGraphTokenCapturedAt = null;

// PSS API tokens (for Premium Plans)
w.__plannerPssToken = null;
w.__plannerPssTokenCapturedAt = null;
w.__plannerPssProjectId = null;

// To Do API context
w.__todoListId = null;
w.__todoToken = null;
w.__todoTokenCapturedAt = null;
w.__todoAnchorMailbox = null; // User's email for Substrate API routing

const originalFetch = window.fetch;

type HeaderSource = HeadersInit | undefined;

function headerFrom(headers: HeaderSource, names: string[]): string | null {
  if (!headers) return null;
  if (headers instanceof Headers) {
    for (const name of names) {
      const value = headers.get(name);
      if (value) return value;
    }
    return null;
  }
  if (Array.isArray(headers)) {
    const lower = names[0].toLowerCase();
    const entry = headers.find(([key]) => key.toLowerCase() === lower);
    return entry ? entry[1] : null;
  }
  if (typeof headers === "object") {
    const record = headers as Record<string, string>;
    for (const name of names) {
      if (record[name]) return record[name];
    }
  }
  return null;
}

// Helper to extract auth header from various formats
function extractAuthHeader(config: RequestInit | undefined, resource: RequestInfo | URL): string | null {
  let authHeader = headerFrom(config?.headers, ["Authorization", "authorization"]);

  // Also check Request object headers
  if (!authHeader && resource instanceof Request) {
    authHeader = resource.headers.get("Authorization") || resource.headers.get("authorization");
  }

  return authHeader;
}

// Helper to extract X-AnchorMailbox header (needed for Substrate API)
function extractAnchorMailbox(config: RequestInit | undefined, resource: RequestInfo | URL): string | null {
  let anchorMailbox = headerFrom(config?.headers, ["X-AnchorMailbox", "x-anchormailbox"]);

  // Also check Request object headers
  if (!anchorMailbox && resource instanceof Request) {
    anchorMailbox = resource.headers.get("X-AnchorMailbox") || resource.headers.get("x-anchormailbox");
  }

  return anchorMailbox;
}

// Extract project ID from PSS API URL
// Format: /projects('{projectId}')/tasks or /projects({projectId})/tasks
// Also try to find msxrm_ pattern anywhere in URL
function extractPssProjectId(url: string): string | null {
  // Try standard /projects('id') pattern
  const match = url.match(/\/projects\(['"]?([^'")]+)['"]?\)/i);
  if (match) return match[1];

  // Try msxrm_ pattern anywhere in URL (query params, etc)
  const msxrmMatch = url.match(/msxrm_[^&"'\s]+/i);
  if (msxrmMatch) return msxrmMatch[0];

  return null;
}

// Extract Dynamics org from PSS API URL
// Format: https://project.microsoft.com/orgXXX.crm3.dynamics.com/api/...
function extractDynamicsOrg(url: string): string | null {
  const match = url.match(/project\.microsoft\.com\/(org[a-f0-9]+\.crm\d*\.dynamics\.com)/i);
  return match ? match[1] : null;
}

// Extract To Do folder ID from Substrate API URL
// Format: /todob2/api/v1/taskfolders/{folderId}/tasks
function extractToDoFolderId(url: string): string | null {
  const match = url.match(/\/taskfolders\/([^/?]+)/i);
  return match ? match[1] : null;
}

window.fetch = async function (this: unknown, ...args: Parameters<typeof fetch>): Promise<Response> {
  const [resource, config] = args;

  // Get URL string
  let url = "";
  if (typeof resource === "string") {
    url = resource;
  } else if (resource instanceof Request) {
    url = resource.url;
  } else if (resource && (resource as unknown as { url?: string }).url) {
    url = (resource as unknown as { url: string }).url;
  }

  // Check if this is a To Do Substrate API call
  if (url && url.includes("substrate.office.com/todob2")) {
    const authHeader = extractAuthHeader(config, resource);
    const anchorMailbox = extractAnchorMailbox(config, resource);

    if (authHeader && authHeader.startsWith("Bearer ")) {
      const token = authHeader.substring(7);

      if (token.length > 50) {
        // Substrate tokens are long but may not be JWTs
        w.__todoToken = token;
        w.__todoTokenCapturedAt = Date.now();
        if (anchorMailbox) {
          w.__todoAnchorMailbox = anchorMailbox;
        }

        // Extract folder ID if present
        const folderId = extractToDoFolderId(url);
        if (folderId) {
          w.__todoListId = folderId;
        }

        // Notify via custom event for To Do
        window.dispatchEvent(
          new CustomEvent("todo-token-captured", {
            detail: {
              token: token,
              listId: folderId,
              anchorMailbox: anchorMailbox,
              timestamp: Date.now(),
              url: url
            }
          })
        );

        // Also post message for cross-context
        window.postMessage(
          {
            type: "TODO_TOKEN_CAPTURED",
            token: token,
            listId: folderId,
            anchorMailbox: anchorMailbox,
            timestamp: Date.now()
          },
          "*"
        );

        console.log("[Planner Exporter] To Do Substrate token captured, folder:", folderId, "anchor:", anchorMailbox);
      }
    }
  }

  // Check if this is a PSS API call (Premium Plans)
  if (url && url.includes("project.microsoft.com")) {
    const authHeader = extractAuthHeader(config, resource);

    if (authHeader && authHeader.startsWith("Bearer ")) {
      const token = authHeader.substring(7);

      if (token.split(".").length === 3) {
        w.__plannerPssToken = token;
        w.__plannerPssTokenCapturedAt = Date.now();

        // Extract project ID from URL
        const projectId = extractPssProjectId(url);
        if (projectId) {
          w.__plannerPssProjectId = projectId;
        }

        // Extract and store Dynamics org from URL
        const dynamicsOrg = extractDynamicsOrg(url);
        if (dynamicsOrg) {
          w.__plannerDynamicsOrg = dynamicsOrg;
          console.log("[Planner Exporter] Dynamics org captured:", dynamicsOrg);
        }

        // Notify via custom event
        window.dispatchEvent(
          new CustomEvent("planner-pss-token-captured", {
            detail: {
              token: token,
              projectId: projectId,
              timestamp: Date.now(),
              url: url
            }
          })
        );

        // Also post message for cross-context
        window.postMessage(
          {
            type: "PLANNER_PSS_TOKEN_CAPTURED",
            token: token,
            projectId: projectId,
            timestamp: Date.now()
          },
          "*"
        );

        console.log("[Planner Exporter] PSS token captured for project:", projectId, "URL:", url);
      }
    }
  }

  // Check if this is a Graph API call or batch call (for Planner)
  if (url && (url.includes("graph.microsoft.com") || url.includes("$batch"))) {
    const authHeader = extractAuthHeader(config, resource);

    // Extract Bearer token
    if (authHeader && authHeader.startsWith("Bearer ")) {
      const token = authHeader.substring(7);

      // Validate it looks like a JWT (has 3 parts)
      if (token.split(".").length === 3) {
        w.__plannerGraphToken = token;
        w.__plannerGraphTokenCapturedAt = Date.now();

        // Notify via custom event
        window.dispatchEvent(
          new CustomEvent("planner-token-captured", {
            detail: {
              token: token,
              timestamp: Date.now(),
              url: url
            }
          })
        );

        // Also post message for cross-context
        window.postMessage(
          {
            type: "PLANNER_TOKEN_CAPTURED",
            token: token,
            timestamp: Date.now()
          },
          "*"
        );
      }
    }
  }

  // Call original fetch
  return originalFetch.apply(this, args);
};

// Also intercept XMLHttpRequest for completeness
interface TrackedXhr extends XMLHttpRequest {
  _plannerUrl?: string;
  _plannerHeaders?: Record<string, string>;
}

const originalXHROpen = XMLHttpRequest.prototype.open;
const originalXHRSetHeader = XMLHttpRequest.prototype.setRequestHeader;

XMLHttpRequest.prototype.open = function (this: TrackedXhr, method: string, url: string | URL, ...rest: unknown[]) {
  this._plannerUrl = String(url);
  this._plannerHeaders = {}; // Store headers for later use
  // `open` has overloads (2 or 5 arguments); forward exactly what the page passed.
  return (originalXHROpen as (...args: unknown[]) => void).apply(this, [method, url, ...rest]);
} as typeof XMLHttpRequest.prototype.open;

XMLHttpRequest.prototype.setRequestHeader = function (this: TrackedXhr, name: string, value: string) {
  // Store all headers for this request
  if (this._plannerHeaders) {
    this._plannerHeaders[name.toLowerCase()] = value;
  }

  // Capture X-AnchorMailbox for Substrate API
  if (this._plannerUrl && this._plannerUrl.includes("substrate.office.com/todob2")) {
    if (name.toLowerCase() === "x-anchormailbox") {
      w.__todoAnchorMailbox = value;
      console.log("[Planner Exporter] X-AnchorMailbox captured via XHR:", value);
    }
  }

  if (this._plannerUrl && name.toLowerCase() === "authorization" && value.startsWith("Bearer ")) {
    const token = value.substring(7);

    // To Do Substrate API
    if (this._plannerUrl.includes("substrate.office.com/todob2")) {
      if (token.length > 50) {
        w.__todoToken = token;
        w.__todoTokenCapturedAt = Date.now();

        const folderId = extractToDoFolderId(this._plannerUrl);
        if (folderId) {
          w.__todoListId = folderId;
        }

        // Get X-AnchorMailbox if already set
        const anchorMailbox = this._plannerHeaders ? this._plannerHeaders["x-anchormailbox"] : w.__todoAnchorMailbox;

        // Post message to content script to store in chrome.storage
        window.postMessage(
          {
            type: "TODO_TOKEN_CAPTURED",
            token: token,
            listId: folderId,
            anchorMailbox: anchorMailbox || w.__todoAnchorMailbox,
            timestamp: Date.now()
          },
          "*"
        );

        console.log("[Planner Exporter] To Do Substrate token captured via XHR, anchor:", anchorMailbox);
      }
    }

    if (token.split(".").length === 3) {
      // PSS API (Premium Plans)
      if (this._plannerUrl.includes("project.microsoft.com")) {
        w.__plannerPssToken = token;
        w.__plannerPssTokenCapturedAt = Date.now();

        const projectId = extractPssProjectId(this._plannerUrl);
        if (projectId) {
          w.__plannerPssProjectId = projectId;
        }
      }

      // Graph API
      if (this._plannerUrl.includes("graph.microsoft.com") || this._plannerUrl.includes("$batch")) {
        w.__plannerGraphToken = token;
        w.__plannerGraphTokenCapturedAt = Date.now();
      }
    }
  }
  return originalXHRSetHeader.apply(this, [name, value]);
};

console.log("[Planner Exporter] Fetch override initialized (Graph + PSS + Substrate)");
