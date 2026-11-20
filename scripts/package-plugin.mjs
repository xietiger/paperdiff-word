import fs from "node:fs/promises";
import path from "node:path";

const root = path.resolve(import.meta.dirname, "..");
const outputRoot = path.join(root, "dist", "paperdiff-word");
const pluginRoot = path.join(outputRoot, "plugins", "paperdiff-word");

if (path.dirname(outputRoot) !== path.join(root, "dist")) {
  throw new Error(`Refusing to replace unexpected output directory: ${outputRoot}`);
}

await fs.rm(outputRoot, { recursive: true, force: true });
await fs.mkdir(pluginRoot, { recursive: true });
await fs.mkdir(path.join(outputRoot, ".agents", "plugins"), { recursive: true });

await fs.cp(path.join(root, "plugins", "paperdiff-word"), pluginRoot, { recursive: true });
for (const entry of ["src", "web", "vendor", "bin"]) {
  await fs.cp(path.join(root, entry), path.join(pluginRoot, entry), { recursive: true });
}
for (const file of ["package.json", "README.md"]) {
  await fs.copyFile(path.join(root, file), path.join(pluginRoot, file));
}

const packageJson = JSON.parse(await fs.readFile(path.join(root, "package.json"), "utf8"));
await fs.writeFile(
  path.join(outputRoot, "package.json"),
  `${JSON.stringify({
    name: "paperdiff-word-bundle",
    version: packageJson.version,
    private: true,
    description: "Standalone Codex plugin marketplace bundle for PaperDiff Word.",
  }, null, 2)}\n`,
);

const marketplace = {
  name: "paperdiff-word",
  interface: {
    displayName: "PaperDiff Word",
  },
  plugins: [
    {
      name: "paperdiff-word",
      source: {
        source: "local",
        path: "./plugins/paperdiff-word",
      },
      policy: {
        installation: "AVAILABLE",
        authentication: "ON_INSTALL",
      },
      category: "Productivity",
    },
  ],
};
await fs.writeFile(
  path.join(outputRoot, ".agents", "plugins", "marketplace.json"),
  `${JSON.stringify(marketplace, null, 2)}\n`,
);

console.log(outputRoot);
