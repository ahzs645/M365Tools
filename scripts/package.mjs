// Builds dist/ and zips it as releases/m365-tools-v<version>.zip.
import { execFileSync } from "node:child_process";
import { mkdir, readFile, rm } from "node:fs/promises";
import { dirname, join, resolve } from "node:path";
import { fileURLToPath } from "node:url";

const root = resolve(dirname(fileURLToPath(import.meta.url)), "..");
const { version } = JSON.parse(await readFile(join(root, "package.json"), "utf8"));

execFileSync(process.execPath, [join(root, "scripts/build.mjs")], { stdio: "inherit" });

const releases = join(root, "releases");
const zip = join(releases, `m365-tools-v${version}.zip`);
await mkdir(releases, { recursive: true });
await rm(zip, { force: true });
execFileSync("zip", ["-qr", zip, "."], { cwd: join(root, "dist"), stdio: "inherit" });
console.log(`Packaged ${zip}`);
