/**
 * Chrome native messaging host. Chrome starts it when the user presses
 * "Start bridge" in Settings → MCP bridge. It listens on a private unix socket
 * and relays each MCP server call to the extension over stdin/stdout.
 */
import { randomUUID } from "node:crypto";
import { chmod, lstat, unlink } from "node:fs/promises";
import { createConnection, createServer, type Server, type Socket } from "node:net";
import { MCP_CALL_TIMEOUT_MS } from "../core/mcp.ts";
import { frame, receiveFrames, socketPath } from "./protocol.ts";
import { parseToolCall } from "./tools.ts";

interface Pending {
  client: Socket;
  timer: NodeJS.Timeout;
}

const pending = new Map<string, Pending>();
const clients = new Set<Socket>();
let server: Server | undefined;
let closing = false;

function drop(client: Socket): void {
  clients.delete(client);
  for (const [id, request] of pending) {
    if (request.client === client) {
      clearTimeout(request.timer);
      pending.delete(id);
    }
  }
}

function respond(client: Socket, result: unknown): void {
  try {
    client.end(frame(result));
  } catch {
    client.destroy();
  }
}

function stop(): void {
  if (closing) return;
  closing = true;
  for (const client of clients) client.destroy();
  server?.close();
  process.stdin.destroy();
}

function onClient(client: Socket): void {
  clients.add(client);
  let dispatched = false;
  client.setTimeout(MCP_CALL_TIMEOUT_MS + 3000, () => client.destroy());
  client.on("error", () => client.destroy());
  client.on("close", () => drop(client));
  receiveFrames(
    client,
    (message) => {
      if (dispatched || closing) return;
      dispatched = true;
      try {
        if (pending.size >= 16) throw new Error("The M365 Tools bridge is busy. Try again shortly.");
        const { tool, input } = (message ?? {}) as { tool?: unknown; input?: unknown };
        const call = parseToolCall(tool, input);
        const id = randomUUID();
        const timer = setTimeout(() => {
          pending.delete(id);
          respond(client, { ok: false, error: "The browser did not answer. Check the outcome before repeating a write." });
        }, MCP_CALL_TIMEOUT_MS);
        pending.set(id, { client, timer });
        process.stdout.write(frame({ type: "call", id, tool: call.name, input: call.input }));
      } catch (error) {
        respond(client, { ok: false, error: error instanceof Error ? error.message : String(error) });
      }
    },
    () => client.destroy()
  );
}

async function removeStaleSocket(path: string): Promise<void> {
  const old = await lstat(path).catch((error: NodeJS.ErrnoException) => {
    if (error.code !== "ENOENT") throw error;
  });
  if (!old) return;
  if (!old.isSocket() || old.uid !== process.getuid?.()) throw new Error("The bridge socket path is unavailable.");
  await new Promise<void>((resolve, reject) => {
    const probe = createConnection(path);
    probe.once("error", (error: NodeJS.ErrnoException) => {
      if (error.code === "ECONNREFUSED" || error.code === "ENOENT") resolve();
      else reject(error);
    });
    probe.once("connect", () => {
      probe.destroy();
      reject(new Error("An M365 Tools bridge is already running. Stop it in the other Chrome profile first."));
    });
  });
  const current = await lstat(path).catch((error: NodeJS.ErrnoException) => {
    if (error.code !== "ENOENT") throw error;
  });
  if (current?.ino === old.ino) await unlink(path);
}

try {
  const path = await socketPath();
  await removeStaleSocket(path);
  server = createServer(onClient);
  await new Promise<void>((resolve, reject) => {
    server!.once("error", reject);
    server!.listen(path, resolve);
  });
  await chmod(path, 0o600);
  process.stdin.on("end", stop);
  process.stdin.on("error", stop);
  process.stdout.on("error", stop);
  process.on("SIGINT", stop);
  process.on("SIGTERM", stop);
  receiveFrames(
    process.stdin,
    (message) => {
      const { type, id, result } = (message ?? {}) as { type?: string; id?: string; result?: unknown };
      if (type !== "result" || !id) return;
      const request = pending.get(id);
      if (!request) return;
      clearTimeout(request.timer);
      pending.delete(id);
      respond(request.client, result);
    },
    stop
  );
  process.stdout.write(frame({ type: "ready" }));
} catch (error) {
  process.stdout.write(frame({ type: "error", error: error instanceof Error ? error.message : String(error) }));
  stop();
  process.exitCode = 1;
}
