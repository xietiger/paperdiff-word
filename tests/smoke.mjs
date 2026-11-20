import assert from "node:assert/strict";
import { spawn } from "node:child_process";
import fs from "node:fs/promises";
import os from "node:os";
import path from "node:path";

const temp = await fs.mkdtemp(path.join(os.tmpdir(), "paperdiff-word-test-"));
process.env.PAPERDIFF_HOME = path.join(temp, "data");
delete process.env.PAPERDIFF_TOWORD_ROOT;

const store = await import("../src/store.mjs");
const exporter = await import("../src/exporter.mjs");
const html = await import("../src/html.mjs");
const templates = await import("../src/templates.mjs");
const renderDocx = await import("../src/render-docx.mjs");
const { guardSourceWrite } = await import("../src/source-guard.mjs");
const { resolvePaperDiffRoot } = await import("../plugins/paperdiff-word/scripts/service.mjs");
const i18n = await import("../web/i18n.js");

assert.equal("annotationsFor" in html, false);
assert.equal("addAnnotation" in store, false);
assert.equal("updateAnnotation" in store, false);
assert.equal("deriveTexTemplate" in store, false);
assert.equal("rerenderTexProject" in store, false);

const guardProject = {
  format: "docx",
  dir: "/tmp/paperdiff/projects/test",
  sourceRoot: "/papers/test",
  absolutePath: "/papers/test/paper.docx",
};
assert.equal(guardSourceWrite(guardProject, {
  tool_name: "Read",
  tool_input: { file_path: "/papers/test/paper.docx" },
}).deny, false);
assert.equal(guardSourceWrite(guardProject, {
  tool_name: "apply_patch",
  tool_input: { patch: "*** Begin Patch\n*** Update File: /papers/test/paper.docx\n*** End Patch" },
}).deny, true);
assert.equal(guardSourceWrite(guardProject, {
  tool_name: "Bash",
  tool_input: { command: "python3 -c \"open('paper.docx','w').write('x')\"" },
}).deny, true);

const englishPreviewCss = templates.templateCSS(
  templates.selectTemplate({}, "elsevier"),
  { cjkRatio: 0 },
);
assert.match(englishPreviewCss, /--pd-page-width:21\.00cm/);
assert.match(englishPreviewCss, /\.pd-role-body\{[^}]*font-size:11\.00pt;.*line-height:16\.50pt/);
assert.doesNotMatch(englishPreviewCss, /texSourceCSS|pd-tex-/);
assert.equal(templates.listTemplates().some((item) => /tex/i.test(item.id)), false);

const tablePreview = renderDocx.renderDocxDocument({
  projectId: "render-check",
  blocks: [{
    k: "tbl",
    id: 1,
    cols: [1152, 2232],
    rows: [{
      header: true,
      cells: [
        { span: 1, blocks: [{ k: "p", id: 1, auto: "tableText", runs: [{ k: "t", s: "A" }] }] },
        { span: 1, blocks: [{ k: "p", id: 2, auto: "tableText", runs: [{ k: "t", s: "B" }] }] },
      ],
    }],
  }],
  mediaBase: "",
  profile: templates.selectTemplate({}, "elsevier"),
  title: "Table",
  cjkRatio: 0,
});
assert.match(tablePreview, /<table class="pd-three-line" style="width:169\.20pt">/);
assert.match(tablePreview, /<col style="width:57\.60pt"><col style="width:111\.60pt">/);

const sampleDocx = path.resolve(import.meta.dirname, "fixtures/crossref-test.docx");
const docxImport = await store.createProjectFromPath(sampleDocx, { templateId: "cnPaper" });
assert.equal(docxImport.project.format, "docx");
assert.equal(docxImport.project.latestVersionId, "v000001");
assert.equal((await store.findProjectByPath(path.dirname(sampleDocx)))?.id, docxImport.project.id);

const currentPath = path.join(docxImport.project.dir, "work", "current.html");
let currentHtml = await fs.readFile(currentPath, "utf8");
assert.match(currentHtml, /PD_BLOCK_START/);
assert.doesNotMatch(currentHtml, /LaTeX 源版式|texSource/);
currentHtml = currentHtml.replace("Cross-Reference", "Cross Reference");
await store.updateWork(docxImport.project.id, currentHtml);
const version = await store.createCheckpoint(docxImport.project.id, {
  title: "Word smoke edit",
  actor: "test",
});
assert.equal(version.id, "v000002");
const diff = await store.diffVersions(docxImport.project.id, version.id, "v000001");
const marked = html.markDiff(diff.old, diff.new);
assert.ok(marked.summary.modified > 0);

const exported = await exporter.exportFinal(docxImport.project.id, {
  target: "docx",
  templateId: "enApa",
});
assert.equal(exported.kind, "docx");
assert.ok((await fs.stat(path.join(docxImport.project.dir, "exports", exported.file))).size > 1000);
await assert.rejects(
  () => exporter.exportFinal(docxImport.project.id, { target: "tex" }),
  /only exports DOCX/,
);

const rejectedTex = path.join(temp, "paper.tex");
await fs.writeFile(rejectedTex, "\\documentclass{article}");
await assert.rejects(
  () => store.createProjectFromPath(rejectedTex),
  /only supports \.docx/,
);

const pluginManifest = JSON.parse(await fs.readFile(
  path.resolve(import.meta.dirname, "../plugins/paperdiff-word/.codex-plugin/plugin.json"),
  "utf8",
));
assert.equal(pluginManifest.name, "paperdiff-word");
assert.equal(pluginManifest.mcpServers, "./.mcp.json");
assert.equal(pluginManifest.skills, "./skills/");
assert.equal(pluginManifest.hooks, undefined);
assert.ok(pluginManifest.interface);
assert.equal(pluginManifest.interface.displayName, "PaperDiff Word");
assert.ok(pluginManifest.interface.defaultPrompt.length >= 1);
assert.equal(pluginManifest.interface.websiteURL, "https://xietiger.github.io/paperdiff-word/");
assert.equal(pluginManifest.interface.privacyPolicyURL, "https://xietiger.github.io/paperdiff-word/privacy.html");
assert.equal(pluginManifest.interface.termsOfServiceURL, "https://xietiger.github.io/paperdiff-word/terms.html");
assert.equal(
  await resolvePaperDiffRoot(),
  path.resolve(import.meta.dirname, ".."),
);

const marketplace = JSON.parse(await fs.readFile(
  path.resolve(import.meta.dirname, "../.agents/plugins/marketplace.json"),
  "utf8",
));
assert.equal(marketplace.plugins[0].name, "paperdiff-word");
assert.equal(marketplace.plugins[0].source.path, "./plugins/paperdiff-word");

const indexHtml = await fs.readFile(
  path.resolve(import.meta.dirname, "../web/index.html"),
  "utf8",
);
assert.match(indexHtml, /<html lang="en">/);
assert.match(indexHtml, /id="btn-language"/);
assert.match(indexHtml, />Review the changes that matter,<br>side by side\.<\/h1>/);
assert.equal(i18n.DEFAULT_LOCALE, "en");
assert.equal(i18n.templateDisplay({ id: "enJournal", name: "中文名", group: "期刊投稿" }, "en").name, "English Journal Submission (General)");

const mcpResponses = await runMcp([
  { jsonrpc: "2.0", id: 1, method: "initialize", params: { protocolVersion: "2024-11-05" } },
  { jsonrpc: "2.0", method: "notifications/initialized" },
  { jsonrpc: "2.0", id: 2, method: "tools/list", params: {} },
]);
assert.equal(mcpResponses.find((item) => item.id === 1)?.result.serverInfo.name, "paperdiff-word");
const toolNames = mcpResponses.find((item) => item.id === 2)?.result.tools.map((tool) => tool.name);
assert.ok(toolNames.includes("paperdiff_word_locate"));
assert.ok(toolNames.includes("paperdiff_word_checkpoint"));
assert.ok(toolNames.includes("paperdiff_word_diff_summary"));
assert.ok(toolNames.includes("paperdiff_word_review_url"));

const integrationPort = 44000 + (process.pid % 1000);
const integrationEnv = {
  ...process.env,
  PAPERDIFF_PORT: String(integrationPort),
  PAPERDIFF_AUTO_OPEN: "0",
};
const doctorOutput = await runNode(
  [path.resolve(import.meta.dirname, "../bin/paperdiff.mjs"), "doctor"],
  { env: integrationEnv },
);
assert.match(doctorOutput, /paperdiff service:/);
const serviceHealth = await waitForHealth(integrationPort);
assert.equal(serviceHealth.name, "paperdiff-word");

process.env.PAPERDIFF_PORT = String(integrationPort);
try {
  const toolResponses = await runMcp([
    { jsonrpc: "2.0", id: 1, method: "initialize", params: { protocolVersion: "2024-11-05" } },
    { jsonrpc: "2.0", method: "notifications/initialized" },
    {
      jsonrpc: "2.0",
      id: 2,
      method: "tools/call",
      params: {
        name: "paperdiff_word_locate",
        arguments: { cwd: path.dirname(sampleDocx) },
      },
    },
  ]);
  const locate = toolResponses.find((item) => item.id === 2);
  assert.equal(locate.result.structuredContent.id, docxImport.project.id);
  assert.match(locate.result.structuredContent.workingFile, /work\/current\.html$/);

  const stopHook = JSON.parse(await runScript(
    path.resolve(import.meta.dirname, "../plugins/paperdiff-word/scripts/event.mjs"),
    JSON.stringify({
      cwd: path.dirname(sampleDocx),
      last_assistant_message: "Integration checkpoint",
    }),
    ["stop"],
    { env: integrationEnv },
  ));
  assert.match(stopHook.systemMessage, /PaperDiff Word/);
} finally {
  delete process.env.PAPERDIFF_PORT;
  try {
    process.kill(serviceHealth.pid, "SIGTERM");
  } catch {
    // The service may already have exited after a failed hook.
  }
}

const guardHook = JSON.parse(await runScript(
  path.resolve(import.meta.dirname, "../plugins/paperdiff-word/scripts/event.mjs"),
  "{}",
  ["guard"],
));
assert.equal(guardHook.hookSpecificOutput.permissionDecision, "deny");

console.log("PaperDiff Word smoke tests passed");

function runMcp(messages) {
  return new Promise((resolve, reject) => {
    const child = spawn(process.execPath, [
      path.resolve(import.meta.dirname, "../plugins/paperdiff-word/scripts/mcp.mjs"),
    ], { stdio: ["pipe", "pipe", "pipe"] });
    let stdout = "";
    let stderr = "";
    child.stdout.on("data", (chunk) => { stdout += chunk; });
    child.stderr.on("data", (chunk) => { stderr += chunk; });
    child.on("error", reject);
    child.on("close", (code) => {
      if (code !== 0) return reject(new Error(stderr || `MCP exited with ${code}`));
      try {
        resolve(stdout.split("\n").filter(Boolean).map((line) => JSON.parse(line)));
      } catch (error) {
        reject(error);
      }
    });
    child.stdin.end(messages.map((message) => JSON.stringify(message)).join("\n"));
  });
}

function runNode(args, { cwd = undefined, env = process.env } = {}) {
  return new Promise((resolve, reject) => {
    const child = spawn(process.execPath, args, { cwd, env, stdio: ["ignore", "pipe", "pipe"] });
    let stdout = "";
    let stderr = "";
    child.stdout.on("data", (chunk) => { stdout += chunk; });
    child.stderr.on("data", (chunk) => { stderr += chunk; });
    child.on("error", reject);
    child.on("close", (code) => {
      if (code !== 0) return reject(new Error(stderr || stdout || `Process exited with ${code}`));
      resolve(stdout.trim());
    });
  });
}

async function waitForHealth(port) {
  const deadline = Date.now() + 8000;
  let lastError = null;
  while (Date.now() < deadline) {
    try {
      const response = await fetch(`http://127.0.0.1:${port}/api/health`);
      if (response.ok) return await response.json();
    } catch (error) {
      lastError = error;
    }
    await new Promise((resolve) => setTimeout(resolve, 120));
  }
  throw lastError || new Error(`PaperDiff service did not start on port ${port}`);
}

function runScript(script, input, args = [], { env = process.env } = {}) {
  return new Promise((resolve, reject) => {
    const child = spawn(process.execPath, [script, ...args], { env, stdio: ["pipe", "pipe", "pipe"] });
    let stdout = "";
    let stderr = "";
    child.stdout.on("data", (chunk) => { stdout += chunk; });
    child.stderr.on("data", (chunk) => { stderr += chunk; });
    child.on("error", reject);
    child.on("close", (code) => {
      if (code !== 0) return reject(new Error(stderr || `Script exited with ${code}`));
      resolve(stdout.trim());
    });
    child.stdin.end(input);
  });
}
