import fs from "node:fs/promises";
import path from "node:path";

const root = path.resolve(import.meta.dirname, "..");
const source = path.join(root, "plugins", "paperdiff-word-dsh");
const outputRoot = path.join(root, "dist", "paperdiff-word-dsh");
const appRoot = path.join(outputRoot, "app");
const TOWORD = path.join(appRoot, "vendor", "toword3");
const WORKSPACE_PACKAGES = ["shared", "crossref", "layout"];

if (path.dirname(outputRoot) !== path.join(root, "dist")) {
  throw new Error(`Refusing to replace unexpected output directory: ${outputRoot}`);
}

await fs.rm(outputRoot, { recursive: true, force: true });
await fs.cp(source, outputRoot, { recursive: true });
await fs.mkdir(appRoot, { recursive: true });

for (const entry of ["src", "web", "vendor", "bin"]) {
  await fs.cp(path.join(root, entry), path.join(appRoot, entry), {
    recursive: true,
    verbatimSymlinks: true,
    filter: source => path.basename(source) !== ".DS_Store",
  });
}
for (const file of ["package.json", "README.md"]) {
  await fs.copyFile(path.join(root, file), path.join(appRoot, file));
}

// The vendored workspace links node_modules/@toword/* to ../packages/*, and Node
// refuses to strip TypeScript types for a file under node_modules. npm also
// packs no symlinks, so a published copy would simply lose these packages.
// Replace each link with a real directory of plain-JS re-export shims whose
// targets stay outside node_modules.
for (const name of WORKSPACE_PACKAGES) {
  await materializeWorkspacePackage(name);
}

console.log(outputRoot);

if (process.argv.includes("--stage")) {
  const stageRoot = path.join(root, "market", "paperdiff-word-dsh");
  if (path.dirname(stageRoot) !== path.join(root, "market")) {
    throw new Error(`Refusing to replace unexpected market directory: ${stageRoot}`);
  }
  await fs.rm(stageRoot, { recursive: true, force: true });
  await fs.mkdir(path.dirname(stageRoot), { recursive: true });
  await fs.cp(outputRoot, stageRoot, { recursive: true });
  // The bundle is a build artifact: keep the vendored `dist/` directories that
  // the repository's root .gitignore excludes, or the installed runtime is
  // missing real files (temml, jszip, markdown-it, …).
  await fs.writeFile(
    path.join(stageRoot, ".gitignore"),
    ["# Generated bundle: track every runtime file.", "!*", ".DS_Store", ""].join("\n"),
  );
  console.log(`staged for a git source: ${stageRoot}`);
}

async function materializeWorkspacePackage(name) {
  const packageDir = path.join(TOWORD, "packages", name);
  const linkDir = path.join(TOWORD, "node_modules", "@toword", name);
  const manifest = JSON.parse(await fs.readFile(path.join(packageDir, "package.json"), "utf8"));
  const entry = manifest.exports ?? { ".": `./src/index.ts` };
  const exports = {};
  const targets = new Map();

  for (const [subpath, target] of Object.entries(entry)) {
    if (typeof target !== "string") {
      throw new Error(`@toword/${name} export "${subpath}" is not a plain path: ${JSON.stringify(target)}`);
    }
    const file = path.basename(target);
    exports[subpath] = `./${file.replace(/\.ts$/, ".js")}`;
    targets.set(file, target);
  }

  await fs.rm(linkDir, { recursive: true, force: true });
  await fs.mkdir(linkDir, { recursive: true });
  await fs.writeFile(path.join(linkDir, "package.json"), `${JSON.stringify({
    name: manifest.name,
    version: manifest.version,
    private: true,
    type: "module",
    exports,
  }, null, 2)}\n`);

  for (const [file, target] of targets) {
    const shim = `export * from ${JSON.stringify(`../../../${path.posix.join("packages", name, target.replace(/^\.\//, ""))}`)}\n`;
    await fs.writeFile(path.join(linkDir, file.replace(/\.ts$/, ".js")), shim);
  }
}
