// Builds the extension into dist/.
//
// Conventions (each module lives in src/modules/<id>/):
//   content/<name>.entry.ts       → dist/<id>/content/<name>.js   isolated-world content script (IIFE)
//   page/**/<name>.entry.ts       → dist/<id>/page/**/<name>.js   page-world (MAIN) script (IIFE)
//   pages/<page>/index.html       → extension page (Vite), served at src/modules/<id>/pages/<page>/index.html
//   static/**                     → dist/<id>/**                  copied as-is (CSS for content scripts, etc.)
//   manifest.fragment.json        → merged into the generated manifest
//
// Content scripts are not listed in the manifest: the background registers
// them per enabled module (see src/background/types.ts).
import { build as esbuildBuild, context as esbuildContext } from "esbuild";
import { cp, mkdir, readFile, readdir, stat, writeFile } from "node:fs/promises";
import { dirname, join, relative, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { build as viteBuild } from "vite";
import { htmlInclude } from "./html-include.mjs";

const root = resolve(dirname(fileURLToPath(import.meta.url)), "..");
const dist = join(root, "dist");
const modulesDir = join(root, "src/modules");
const isWatch = process.argv.includes("--watch");

async function exists(path) {
  return stat(path).then(() => true, () => false);
}

async function walk(dir) {
  if (!(await exists(dir))) return [];
  const out = [];
  for (const entry of await readdir(dir, { withFileTypes: true })) {
    const full = join(dir, entry.name);
    if (entry.isDirectory()) out.push(...(await walk(full)));
    else out.push(full);
  }
  return out;
}

async function moduleIds() {
  return (await readdir(modulesDir, { withFileTypes: true })).filter((d) => d.isDirectory()).map((d) => d.name);
}

async function discover() {
  const pages = { sidepanel: join(root, "sidepanel.html") };
  const scripts = [];
  for (const id of await moduleIds()) {
    const base = join(modulesDir, id);
    for (const file of await walk(join(base, "pages"))) {
      if (file.endsWith("/index.html")) {
        const name = relative(join(base, "pages"), dirname(file)).replaceAll("/", "-");
        pages[`${id}-${name}`] = file;
      }
    }
    for (const kind of ["content", "page"]) {
      for (const file of await walk(join(base, kind))) {
        if (!file.endsWith(".entry.ts")) continue;
        const rel = relative(join(base, kind), file).replace(/\.entry\.ts$/, ".js");
        scripts.push({ in: file, out: join(dist, id, kind, rel) });
      }
    }
  }
  return { pages, scripts };
}

function viteConfig(pages) {
  return {
    configFile: false,
    root,
    base: "./",
    mode: isWatch ? "development" : "production",
    logLevel: "warn",
    plugins: [htmlInclude({ root, entries: Object.values(pages).map((p) => relative(root, p)) })],
    build: {
      outDir: dist,
      emptyOutDir: true,
      sourcemap: isWatch ? "inline" : false,
      target: "chrome120",
      rollupOptions: {
        input: pages,
        output: {
          entryFileNames: "assets/[name]-[hash].js",
          chunkFileNames: "assets/[name]-[hash].js",
          assetFileNames: "assets/[name]-[hash][extname]"
        }
      },
      ...(isWatch ? { watch: {} } : {})
    }
  };
}

const common = {
  absWorkingDir: root,
  bundle: true,
  legalComments: "none",
  logLevel: "warning",
  platform: "browser",
  target: "chrome120",
  sourcemap: isWatch ? "inline" : false
};

function esbuildOptions(scripts) {
  return [
    { ...common, entryPoints: [join(root, "src/background/index.ts")], outfile: join(dist, "background.js"), format: "esm" },
    ...scripts.map((s) => ({ ...common, entryPoints: [s.in], outfile: s.out, format: "iife" }))
  ];
}

async function copyStatic() {
  for (const id of await moduleIds()) {
    const from = join(modulesDir, id, "static");
    if (await exists(from)) {
      await cp(from, join(dist, id), { recursive: true, filter: (src) => !src.split("/").pop().startsWith(".") });
    }
  }
}

async function buildCompanions() {
  await cp(join(root, "README.md"), join(dist, "README.md"));
  await cp(join(root, "docs"), join(dist, "docs"), { recursive: true });
  await cp(join(modulesDir, "planner/tools"), join(dist, "companion/planner"), { recursive: true });
  const outdir = join(dist, "companion/mcp");
  await esbuildBuild({
    entryPoints: ["host", "server"].map(name => join(root, "src/mcp", name + ".ts")),
    outdir, bundle: true, platform: "node", target: "node22.18", format: "esm",
    outExtension: { ".js": ".mjs" },
    banner: { js: 'import { createRequire } from "node:module"; const require = createRequire(import.meta.url);' }
  });
  await cp(join(root, "scripts/install-mcp-host.mjs"), join(outdir, "install-mcp-host.mjs"));
}

async function writeManifest() {
  const pkg = JSON.parse(await readFile(join(root, "package.json"), "utf8"));
  const manifest = JSON.parse(await readFile(join(root, "src/manifest.base.json"), "utf8"));
  manifest.version = pkg.version;
  const union = (a = [], b = []) => [...new Set([...a, ...b])];
  for (const id of await moduleIds()) {
    const path = join(modulesDir, id, "manifest.fragment.json");
    if (!(await exists(path))) continue;
    const fragment = JSON.parse(await readFile(path, "utf8"));
    for (const key of ["permissions", "host_permissions", "optional_host_permissions", "optional_permissions"]) {
      if (fragment[key]) manifest[key] = union(manifest[key], fragment[key]);
    }
    if (fragment.web_accessible_resources) {
      manifest.web_accessible_resources = [...(manifest.web_accessible_resources ?? []), ...fragment.web_accessible_resources];
    }
  }
  await writeFile(join(dist, "manifest.json"), JSON.stringify(manifest, null, 2) + "\n");
}

async function run() {
  const { pages, scripts } = await discover();
  if (isWatch) {
    await viteBuild(viteConfig(pages));
    const contexts = await Promise.all(esbuildOptions(scripts).map((o) => esbuildContext(o)));
    await Promise.all(contexts.map((c) => c.watch()));
    await copyStatic();
    await buildCompanions();
    await writeManifest();
    console.log("Watching pages, background and module scripts…");
    return;
  }
  await viteBuild(viteConfig(pages));
  await Promise.all(esbuildOptions(scripts).map((o) => esbuildBuild(o)));
  await copyStatic();
  await buildCompanions();
  await mkdir(dist, { recursive: true });
  await writeManifest();
  console.log(`Built ${Object.keys(pages).length} pages and ${scripts.length + 1} scripts into dist/.`);
}

run().catch((error) => {
  console.error(error);
  process.exitCode = 1;
});
