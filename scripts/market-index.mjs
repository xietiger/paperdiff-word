import fs from "node:fs/promises";
import path from "node:path";

const root = path.resolve(import.meta.dirname, "..");
const bundleRoot = path.join(root, "dist", "paperdiff-word-dsh");
const MARKET_CATEGORY = { id: "productivity", title: { en: "Productivity", zh: "效率" } };
const MAX_INLINE_ICON_BYTES = 32 * 1024;

const options = parseArgs();
const outIndex = path.resolve(root, options.out ?? path.join("dist", "market", "index.json"));

const manifest = JSON.parse(await fs.readFile(path.join(bundleRoot, "package.json"), "utf8"));
if (manifest.private) throw new Error(`${manifest.name} is private; a market bundle must be publishable`);
if (!manifest.dsh?.bundle?.patch) throw new Error(`${manifest.name} declares no dsh.bundle.patch`);
if (!/^\d+\.\d+\.\d+(?:-[0-9A-Za-z.-]+)?$/.test(manifest.version)) {
  throw new Error(`version is not exact SemVer: ${manifest.version}`);
}
if (!manifest.engines?.dsh) throw new Error("engines.dsh is required so readers can judge compatibility");

const english = JSON.parse(await fs.readFile(path.join(bundleRoot, "locale", "en.json"), "utf8")).meta;
const chinese = JSON.parse(await fs.readFile(path.join(bundleRoot, "locale", "zh.json"), "utf8")).meta;
if (!english?.title || !english?.description) throw new Error("locale/en.json needs meta.title and meta.description");

const icon = await fs.readFile(path.join(bundleRoot, "icon.svg"));
if (icon.length > MAX_INLINE_ICON_BYTES) throw new Error(`icon is ${icon.length} bytes; inline icons are capped at ${MAX_INLINE_ICON_BYTES}`);

const publishedAt = publishedTimestamp();
const repository = repositoryPage(manifest.repository);
const keywords = (manifest.keywords ?? []).filter(keyword => !keyword.startsWith("dsh"));
const source = installSource(options);
const installTarget = source.type === "git"
  ? `git+${source.url}.git#${source.commit}${source.path ? `&path:/${source.path}` : ""}`
  : `${manifest.name}@${manifest.version}`;

const index = {
  format: 1,
  title: localized(english.title, chinese.title),
  description: localized(english.description, chinese.description),
  metadata: {
    categories: { [MARKET_CATEGORY.id]: { title: MARKET_CATEGORY.title } },
    labels: {},
    sortKeys: {},
  },
  plugins: [
    {
      name: manifest.name,
      title: localized(english.title, chinese.title),
      description: localized(english.description, chinese.description),
      icon: `data:image/svg+xml;base64,${icon.toString("base64")}`,
      author: manifest.author?.name ?? "PaperDiff",
      homepage: manifest.homepage,
      repository,
      metadata: {
        category: MARKET_CATEGORY.id,
        keywords,
        labels: [],
        sortKeys: {},
      },
      versions: [
        {
          version: manifest.version,
          publishTimestamp: publishedAt,
          source,
          engines: { dsh: manifest.engines.dsh },
        },
      ],
    },
  ],
};

await fs.mkdir(path.dirname(outIndex), { recursive: true });
await fs.writeFile(outIndex, `${JSON.stringify(index, null, 2)}\n`);

console.log(outIndex);
console.log(`plugin ${index.plugins[0].name}@${manifest.version}, install target ${installTarget}`);

function parseArgs() {
  const options = { source: "npm" };
  for (let index = 0; index < process.argv.length; index += 1) {
    const flag = process.argv[index];
    if (!flag.startsWith("--")) continue;
    const value = process.argv[index + 1];
    if (value === undefined || value.startsWith("--")) throw new Error(`${flag} needs a value`);
    options[flag.slice(2)] = value;
    index += 1;
  }
  if (options.source !== "npm" && options.source !== "git") {
    throw new Error(`--source must be npm or git, got ${options.source}`);
  }
  return options;
}

function installSource(input) {
  if (input.source === "npm") return { type: "npm" };
  if (!input.url) throw new Error("--source git needs --url https://github.com/<owner>/<repo>");
  const url = input.url.replace(/\.git$/, "").replace(/\/$/, "");
  if (!/^https:\/\/[^/]+\/[^/]+\/[^/]+$/.test(url)) {
    throw new Error(`--url must be a canonical https repository page without credentials, query, or fragment: ${input.url}`);
  }
  if (!/^[0-9a-f]{40}$/.test(input.commit ?? "")) {
    throw new Error(`--commit must be a full 40-character lowercase commit SHA, got ${input.commit}`);
  }
  const source = { type: "git", url, commit: input.commit };
  if (input.path !== undefined) {
    const directory = input.path.replace(/^\/+/, "").replace(/\/$/, "");
    if (!directory || directory.includes("..")) throw new Error(`--path is not a relative package directory: ${input.path}`);
    source.path = directory;
  }
  return source;
}

function localized(primary, fallback) {
  return fallback ? { en: primary, zh: fallback } : primary;
}

function repositoryPage(repository) {
  if (!repository?.url) return undefined;
  const url = repository.url.replace(/^git\+/, "").replace(/\.git$/, "");
  return repository.directory ? { url, directory: repository.directory } : { url };
}

function publishedTimestamp() {
  const configured = process.env.PAPERDIFF_PUBLISHED_AT;
  if (!configured) return Math.floor(Date.now() / 1000);
  const numeric = Number(configured);
  if (Number.isInteger(numeric) && numeric > 0) return numeric;
  const parsed = Date.parse(configured);
  if (Number.isNaN(parsed)) throw new Error(`PAPERDIFF_PUBLISHED_AT is not a time: ${configured}`);
  return Math.floor(parsed / 1000);
}
