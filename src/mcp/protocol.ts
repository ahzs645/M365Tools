/**
 * Length-prefixed JSON framing, shared by Chrome native messaging (stdin/stdout
 * of the host) and the private unix socket between the host and the MCP server.
 */
import { lstat, mkdir } from "node:fs/promises";
import { endianness, homedir } from "node:os";
import { join } from "node:path";
import type { Readable } from "node:stream";
import { MAX_NATIVE_PAYLOAD } from "../core/mcp.ts";

const bigEndian = endianness() === "BE";
const limit = MAX_NATIVE_PAYLOAD + 4096;

export function stateDirectory(): string {
  return process.env.M365_TOOLS_SOCKET_DIR || join(homedir(), ".m365-tools");
}

export async function socketPath(): Promise<string> {
  const directory = stateDirectory();
  await mkdir(directory, { mode: 0o700, recursive: true });
  const stat = await lstat(directory);
  if (!stat.isDirectory() || stat.uid !== process.getuid?.() || (stat.mode & 0o077) !== 0) {
    throw new Error("The M365 Tools socket directory must be private and owned by your account.");
  }
  const path = join(directory, "bridge.sock");
  if (Buffer.byteLength(path) > 103) throw new Error("The M365 Tools socket path is too long.");
  return path;
}

export function frame(value: unknown): Buffer {
  const json = Buffer.from(JSON.stringify(value));
  if (json.length > limit) throw new Error("The bridge message exceeds the size limit.");
  const header = Buffer.alloc(4);
  if (bigEndian) header.writeUInt32BE(json.length);
  else header.writeUInt32LE(json.length);
  return Buffer.concat([header, json]);
}

export function receiveFrames(
  stream: Readable,
  onMessage: (message: unknown) => void,
  onError: (error: Error) => void
): void {
  let remaining = Buffer.alloc(0);
  let failed = false;
  stream.on("data", (chunk: Buffer) => {
    if (failed) return;
    remaining = Buffer.concat([remaining, chunk]);
    try {
      while (remaining.length >= 4) {
        const size = bigEndian ? remaining.readUInt32BE() : remaining.readUInt32LE();
        if (!size || size > limit) throw new Error("Invalid bridge message size.");
        if (remaining.length < 4 + size) break;
        const message: unknown = JSON.parse(remaining.subarray(4, 4 + size).toString("utf8"));
        // A subarray, even an empty one, keeps its backing buffer alive between calls.
        // Clear the consumed bytes of our private copy, which may contain a shared image.
        remaining.fill(0, 0, 4 + size);
        remaining = remaining.subarray(4 + size);
        onMessage(message);
      }
    } catch (error) {
      failed = true;
      onError(error instanceof Error ? error : new Error(String(error)));
    }
  });
}
