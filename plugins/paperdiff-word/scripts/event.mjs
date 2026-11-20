import { spawn } from "node:child_process";
import { BASE_URL, postJSON } from "./service.mjs";

const event = process.argv[2] || "stop";
const parsedInput = await readStdin();

if (event === "guard" && (!parsedInput || !parsedInput.cwd || !parsedInput.tool_name)) {
  denyGuard("PaperDiff Word received incomplete PreToolUse input");
  process.exit(0);
}

const input = parsedInput || {};

try {
  if (event === "guard") {
    const result = await postJSON("/api/events/guard", {
      cwd: input.cwd,
      tool_name: input.tool_name,
      tool_input: input.tool_input,
    });
    if (result.deny) {
      process.stdout.write(JSON.stringify({
        hookSpecificOutput: {
          hookEventName: "PreToolUse",
          permissionDecision: "deny",
          permissionDecisionReason: result.reason,
        },
      }));
    }
  } else if (event === "stop") {
    const result = await postJSON("/api/events/stop", {
      cwd: input.cwd,
      session_id: input.session_id,
      turn_id: input.turn_id,
      agent: "codex",
      last_message: input.last_assistant_message,
    });
    if (result.created && result.url && process.env.PAPERDIFF_AUTO_OPEN !== "0") {
      openURL(`${BASE_URL}${result.url}`);
    }
    process.stdout.write(JSON.stringify({
      systemMessage: result.created
        ? `PaperDiff Word saved ${result.version.id} and opened the visual review.`
        : "PaperDiff Word found no content changes.",
    }));
  }
} catch (error) {
  if (event === "guard") {
    denyGuard(`PaperDiff Word source guard unavailable; refusing write to protect the manuscript: ${error.message}`);
  } else {
    process.stdout.write(JSON.stringify({
      systemMessage: `PaperDiff Word checkpoint failed: ${error.message}`,
    }));
  }
}

async function readStdin() {
  const chunks = [];
  for await (const chunk of process.stdin) chunks.push(chunk);
  if (!chunks.length) return null;
  try {
    return JSON.parse(Buffer.concat(chunks).toString("utf8"));
  } catch {
    return null;
  }
}

function denyGuard(reason) {
  process.stdout.write(JSON.stringify({
    hookSpecificOutput: {
      hookEventName: "PreToolUse",
      permissionDecision: "deny",
      permissionDecisionReason: reason,
    },
  }));
}

function openURL(url) {
  const command = process.platform === "darwin" ? "open" : process.platform === "win32" ? "cmd" : "xdg-open";
  const args = process.platform === "win32" ? ["/c", "start", "", url] : [url];
  const child = spawn(command, args, { detached: true, stdio: "ignore" });
  child.unref();
}
