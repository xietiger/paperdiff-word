import fs from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import { spawn } from "node:child_process";

export const PORT = Number(process.env.PAPERDIFF_PORT || 43118);
export const BASE_URL = `http://127.0.0.1:${PORT}`;

let starting = null;

export async function resolvePaperDiffRoot() {
  const configured = String(process.env.PAPERDIFF_ROOT || "").trim();
  const candidates = configured ? [configured] : [];
  const codexHome = process.env.CODEX_HOME
    ? path.resolve(process.env.CODEX_HOME)
    : path.join(os.homedir(), ".codex");
  const configFile = path.join(codexHome, "config.toml");
  const config = await fs.readFile(configFile, "utf8").catch(() => "");
  const marketplace = config.match(
    /^\s*\[marketplaces\.paperdiff-word-local\]\s*\r?\n([\s\S]*?)(?=^\s*\[|\z)/m,
  )?.[1];
  const source = marketplace?.match(/^\s*source\s*=\s*"([^"]+)"/m)?.[1];
  if (source) candidates.push(source);
  candidates.push(path.resolve(import.meta.dirname, ".."));

  let current = process.cwd();
  while (current && current !== path.dirname(current)) {
    candidates.push(current);
    current = path.dirname(current);
  }

  for (const candidate of candidates) {
    const root = path.resolve(candidate);
    const packageFile = await fs.readFile(path.join(root, "package.json"), "utf8").catch(() => null);
    if (!packageFile) continue;
    try {
      const packageName = JSON.parse(packageFile).name;
      if (packageName === "paperdiff-word" || packageName === "paperdiff") return root;
    } catch {
      // Ignore unrelated or malformed package files while resolving the app root.
    }
  }
  throw new Error("Cannot locate the PaperDiff application directory. Set PAPERDIFF_ROOT.");
}

export async function serviceHealth() {
  try {
    const response = await fetch(`${BASE_URL}/api/health`, {
      signal: AbortSignal.timeout(1000),
    });
    if (!response.ok) return null;
    return await response.json();
  } catch {
    return null;
  }
}

export async function ensureService({ timeoutMs = 6000 } = {}) {
  const health = await serviceHealth();
  if (health) return health;
  if (!starting) {
    starting = startService().finally(() => {
      starting = null;
    });
  }
  await starting;
  const deadline = Date.now() + timeoutMs;
  while (Date.now() < deadline) {
    const ready = await serviceHealth();
    if (ready) return ready;
    await new Promise((resolve) => setTimeout(resolve, 180));
  }
  throw new Error(`PaperDiff service did not become ready at ${BASE_URL}`);
}

export async function postJSON(pathname, body) {
  await ensureService();
  const response = await fetch(`${BASE_URL}${pathname}`, {
    method: "POST",
    headers: { "content-type": "application/json" },
    body: JSON.stringify(body),
  });
  return parseResponse(response);
}

export async function requestJSON(pathname, options = {}, { ensure = true } = {}) {
  if (ensure) await ensureService();
  const response = await fetch(`${BASE_URL}${pathname}`, {
    method: options.method || "GET",
    headers: options.body ? { "content-type": "application/json" } : undefined,
    body: options.body ? JSON.stringify(options.body) : undefined,
  });
  return parseResponse(response);
}

async function parseResponse(response) {
  const body = await response.json().catch(() => ({}));
  if (!response.ok) {
    const error = new Error(body.error || `Request failed: ${response.status}`);
    error.status = response.status;
    throw error;
  }
  return body;
}

async function startService() {
  const root = await resolvePaperDiffRoot();
  const child = spawn(process.execPath, [
    "--experimental-strip-types",
    path.join(root, "src/server.mjs"),
  ], {
    cwd: root,
    detached: true,
    stdio: "ignore",
    env: {
      ...process.env,
      PAPERDIFF_ROOT: root,
    },
  });
  child.unref();
}
