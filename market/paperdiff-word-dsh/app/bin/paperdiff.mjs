#!/usr/bin/env node
import { spawn } from "node:child_process";
import fs from "node:fs/promises";
import path from "node:path";

const serviceModule = await resolveServiceModule();
const { BASE_URL, ensureService, requestJSON } = await import(serviceModule.href);

const [command, ...args] = process.argv.slice(2);

try {
  switch (command) {
    case "start":
      startServer();
      break;
    case "import":
      await importPath(positionals(args)[0]);
      break;
    case "checkpoint":
      await checkpoint(
        positionals(args).join(" ") || "Manual checkpoint",
        optionValue(args, "--project"),
      );
      break;
    case "open":
      await openProject(positionals(args)[0], optionValue(args, "--project"));
      break;
    case "locate":
      await locate(optionValue(args, "--project"));
      break;
    case "doctor":
      await doctor();
      break;
    case "help":
    case "--help":
    case "-h":
    case undefined:
      usage();
      break;
    default:
      console.error(`Unknown command: ${command}`);
      usage();
      process.exitCode = 2;
  }
} catch (error) {
  console.error(error.message || String(error));
  process.exitCode = typeof error.status === "number" ? 1 : 2;
}

function usage() {
  console.log(`PaperDiff Word

Usage:
  paperdiff-word start                    Start the local service
  paperdiff-word import <file.docx>       Import a Word document
  paperdiff-word checkpoint [message]     Save current work HTML as a version
  paperdiff-word open [project-version]   Open the local review UI
  paperdiff-word locate                   Show the project for the current directory
  paperdiff-word doctor                   Check local rendering dependencies

Environment:
  PAPERDIFF_PORT=43118
  PAPERDIFF_HOME=/path/to/.paperdiff

Development override:
  PAPERDIFF_TOWORD_ROOT=/path/to/toword3
`);
}

function startServer() {
  const server = path.resolve(import.meta.dirname, "../src/server.mjs");
  const child = spawn(process.execPath, ["--experimental-strip-types", server], {
    stdio: "inherit",
    env: process.env,
  });
  child.on("exit", (code) => { process.exitCode = code ?? 0; });
}

async function resolveServiceModule() {
  const candidates = [
    new URL("../scripts/service.mjs", import.meta.url),
    new URL("../plugins/paperdiff-word/scripts/service.mjs", import.meta.url),
  ];
  for (const candidate of candidates) {
    if (await fs.access(candidate).then(() => true, () => false)) return candidate;
  }
  throw new Error("Cannot locate PaperDiff service.mjs");
}

async function importPath(localPath) {
  if (!localPath) return usage();
  const templateId = optionValue(args, "--template") || "enJournal";
  const result = await requestJSON("/api/projects/import", {
    method: "POST",
    body: { path: localPath, templateId },
  });
  console.log(JSON.stringify(result, null, 2));
  await openURL(`${BASE_URL}/p/${result.project.id}/v/${result.project.latestVersionId}`);
}

async function checkpoint(message, requestedProjectId) {
  const project = await resolveProject(requestedProjectId);
  const result = await requestJSON(`/api/projects/${project.id}/checkpoint`, {
    method: "POST",
    body: { title: message, actor: "cli", kind: "manual" },
  });
  console.log(JSON.stringify(result, null, 2));
}

async function openProject(target, requestedProjectId) {
  const project = await resolveProject(requestedProjectId, target);
  if (!project) throw new Error("No PaperDiff project found");
  if (target && /^v\d+$/.test(target)) {
    return openURL(`${BASE_URL}/p/${project.id}/v/${target}`);
  }
  await openURL(`${BASE_URL}/p/${project.id}/v/${project.latestVersionId}`);
}

async function locate(requestedProjectId) {
  const project = await resolveProject(requestedProjectId);
  console.log(JSON.stringify({
    id: project.id,
    title: project.title,
    format: project.format,
    sourcePath: project.absolutePath,
    latestVersionId: project.latestVersionId,
    workingFile: project.workingFile,
  }, null, 2));
}

async function doctor() {
  const checks = [];
  checks.push(await checkCommand("node", ["--version"]));
  checks.push(await checkCommand("pandoc", ["--version"]));
  const health = await ensureService().catch(() => null);
  checks.push({ name: "paperdiff service", ok: !!health, detail: health ? health.root : "failed to start" });
  console.log(checks.map((item) => `${item.ok ? "✓" : "✗"} ${item.name}: ${item.detail}`).join("\n"));
  if (checks.some((item) => !item.ok)) process.exitCode = 1;
}

async function checkCommand(command, args) {
  const child = spawn(command, args);
  let output = "";
  child.stdout.on("data", (chunk) => { output += chunk; });
  child.stderr.on("data", (chunk) => { output += chunk; });
  const result = await new Promise((resolve) => child.on("close", (code) => resolve(code)));
  return { name: command, ok: result === 0, detail: output.split("\n")[0] || "not installed" };
}

async function resolveProject(requestedProjectId, target = null) {
  await ensureService();
  const projects = await requestJSON("/api/projects");
  if (requestedProjectId) {
    const project = projects.projects.find((item) => item.id === requestedProjectId);
    if (!project) throw Object.assign(new Error(`Project not found: ${requestedProjectId}`), { status: 404 });
    const detail = await requestJSON(`/api/projects/${encodeURIComponent(project.id)}`);
    return detail;
  }
  if (target) {
    const project = projects.projects.find((item) => item.id === target);
    if (project) return requestJSON(`/api/projects/${encodeURIComponent(project.id)}`);
  }
  try {
    const resolved = await requestJSON(
      `/api/projects/resolve?cwd=${encodeURIComponent(process.cwd())}`,
    );
    return resolved.project;
  } catch (error) {
    if (error.status !== 404) throw error;
    if (projects.projects.length === 1) {
      const project = projects.projects[0];
      return requestJSON(`/api/projects/${encodeURIComponent(project.id)}`);
    }
    throw new Error(
      `No PaperDiff project matches ${process.cwd()}. Run this command from the manuscript directory or pass --project <id>.`,
    );
  }
}

function optionValue(values, option) {
  const index = values.indexOf(option);
  return index >= 0 ? values[index + 1] : null;
}

function positionals(values) {
  const output = [];
  for (let index = 0; index < values.length; index += 1) {
    if (values[index].startsWith("--")) {
      index += 1;
      continue;
    }
    output.push(values[index]);
  }
  return output;
}

async function openURL(url) {
  const command = process.platform === "darwin" ? "open" : process.platform === "win32" ? "cmd" : "xdg-open";
  const args = process.platform === "win32" ? ["/c", "start", "", url] : [url];
  const child = spawn(command, args, { detached: true, stdio: "ignore" });
  child.unref();
  console.log(url);
}
