import { spawn } from "node:child_process";
import readline from "node:readline";
import path from "node:path";

const pluginPath = path.resolve(
  process.argv[2] || path.join(import.meta.dirname, "../dist/paperdiff-word/plugins/paperdiff-word"),
);
const discoverability = String(process.env.PAPERDIFF_SHARE_VISIBILITY || "LISTED").toUpperCase();
if (!["LISTED", "UNLISTED", "PRIVATE"].includes(discoverability)) {
  throw new Error("PAPERDIFF_SHARE_VISIBILITY must be LISTED, UNLISTED, or PRIVATE");
}

const child = spawn("codex", ["app-server", "--stdio"], {
  cwd: pluginPath,
  stdio: ["pipe", "pipe", "pipe"],
});
const lines = readline.createInterface({ input: child.stdout, crlfDelay: Infinity });
let settled = false;
let shareResult = null;
const timer = setTimeout(() => finish(new Error("Plugin sharing timed out after 180 seconds")), 180_000);

child.stderr.on("data", (chunk) => {
  const message = chunk.toString().trim();
  if (message) process.stderr.write(`${message}\n`);
});
child.on("error", finish);
child.on("close", (code) => {
  if (!settled) finish(new Error(`Codex app-server exited with code ${code}`));
});

lines.on("line", (line) => {
  let message;
  try {
    message = JSON.parse(line);
  } catch {
    return;
  }
  if (message.id === 1) {
    if (message.error) return finish(new Error(message.error.message || "Codex app-server initialization failed"));
    const initialDiscoverability = discoverability === "LISTED" ? "UNLISTED" : discoverability;
    send({
      id: 2,
      method: "plugin/share/save",
      params: {
        pluginPath,
        discoverability: initialDiscoverability,
      },
    });
  }
  if (message.id === 2) {
    if (message.error) return finish(new Error(message.error.message || "Plugin sharing failed"));
    shareResult = message.result;
    if (discoverability !== "LISTED") {
      process.stdout.write(`${JSON.stringify(message.result, null, 2)}\n`);
      return finish();
    }
    send({
      id: 3,
      method: "plugin/share/updateTargets",
      params: {
        remotePluginId: message.result.remotePluginId,
        discoverability: "LISTED",
        shareTargets: [],
      },
    });
  }
  if (message.id === 3) {
    if (message.error) return finish(new Error(message.error.message || "Plugin marketplace listing failed"));
    process.stdout.write(`${JSON.stringify({ ...shareResult, ...message.result }, null, 2)}\n`);
    finish();
  }
});

send({
  id: 1,
  method: "initialize",
  params: {
    clientInfo: {
      name: "paperdiff-word-release",
      title: "PaperDiff Word Release",
      version: "0.2.0",
    },
    capabilities: {
      experimentalApi: true,
    },
  },
});

function send(message) {
  child.stdin.write(`${JSON.stringify(message)}\n`);
}

function finish(error = null) {
  if (settled) return;
  settled = true;
  clearTimeout(timer);
  lines.close();
  child.stdin.end();
  if (!child.killed) child.kill("SIGTERM");
  if (error) {
    console.error(error.message);
    process.exitCode = 1;
  }
}
