import fs from "node:fs/promises";
import http from "node:http";
import path from "node:path";
import { URL } from "node:url";
import {
  ROOT,
  createCheckpoint,
  createProjectFromPath,
  deleteVersions,
  diffVersions,
  ensureStore,
  findProjectByPath,
  getProject,
  listProjects,
  listCustomTemplates,
  listVersions,
  projectPageFile,
  readVersionHtml,
  replaceAsset,
  setPinned,
  saveCustomTemplate,
  updateProjectTemplate,
  updateWork,
} from "./store.mjs";
import { exportFinal, previewFinal } from "./exporter.mjs";
import { markDiff } from "./html.mjs";
import { guardSourceWrite } from "./source-guard.mjs";
import { listTemplates } from "./templates.mjs";
import { TOWORD_ROOT, towordLayout } from "./toword.mjs";
import { mimeFor, runProcess, safeJoin, sha256 } from "./util.mjs";

const DEFAULT_PORT = Number(process.env.PAPERDIFF_PORT || 43118);
const HOST = process.env.PAPERDIFF_HOST || "127.0.0.1";
const WEB_ROOT = path.resolve(import.meta.dirname, "../web");
const MAX_BODY = 100 * 1024 * 1024;
const clients = new Set();
const knownProjects = new Map();

const server = http.createServer(async (request, response) => {
  try {
    const url = new URL(request.url, `http://${request.headers.host || `${HOST}:${DEFAULT_PORT}`}`);
    if (url.pathname.startsWith("/api/")) {
      await handleAPI(request, response, url);
      return;
    }
    await serveStatic(response, url.pathname);
  } catch (error) {
    sendJSON(response, error.status || 500, {
      error: error.message || "Internal server error",
      code: error.code,
      details: error.details,
      blockId: error.blockId,
    });
  }
});

async function handleAPI(request, response, url) {
  const method = request.method || "GET";
  if (method === "GET" && url.pathname === "/api/health") {
    return sendJSON(response, 200, {
      ok: true,
      name: "paperdiff-word",
      pid: process.pid,
      root: ROOT,
      towordRoot: TOWORD_ROOT,
    });
  }
  if (method === "GET" && url.pathname === "/api/templates") {
    return sendJSON(response, 200, { templates: listTemplates(null, await listCustomTemplates()) });
  }
  if (method === "POST" && url.pathname === "/api/formula/to-latex") {
    const body = await readJSONBody(request);
    const result = await runProcess("pandoc", [
      "--from=html",
      "--to=latex",
      "--wrap=none",
    ], { input: body.html || "" });
    const latex = result.stdout.trim()
      .replace(/^\{?\\\(/, "")
      .replace(/\\\)\}?$/, "")
      .replace(/^\{?\\\[/, "")
      .replace(/\\\]\}?$/, "")
      .trim();
    return sendJSON(response, 200, { latex });
  }
  if (method === "POST" && url.pathname === "/api/templates/extract") {
    const body = await readJSONBody(request);
    const fileName = path.basename(body.name || "template.docx");
    if (!/\.docx$/i.test(fileName)) {
      return sendJSON(response, 400, { error: "Please select a .docx template file" });
    }
    const bytes = new Uint8Array(Buffer.from(body.data || "", "base64"));
    const result = await towordLayout.template(bytes, fileName);
    const profile = result.profile;
    profile.id = `custom-${sha256(JSON.stringify(profile)).slice(0, 12)}`;
    profile.name = body.label || fileName.replace(/\.docx$/i, "");
    profile.group = "My Templates";
    await saveCustomTemplate(profile);
    return sendJSON(response, 201, {
      template: {
        id: profile.id,
        name: profile.name,
        group: profile.group,
        desc: profile.desc,
      },
    });
  }
  if (method === "GET" && url.pathname === "/api/projects") {
    return sendJSON(response, 200, { projects: await listProjects() });
  }
  if (method === "POST" && url.pathname === "/api/projects/import") {
    const body = await readJSONBody(request);
    let importedPath = body.path;
    let temporaryFile = null;
    try {
      if (!importedPath && body.data) {
        const fileName = path.basename(String(body.name || "paper.docx"));
        if (!/\.docx$/i.test(fileName)) {
          return sendJSON(response, 400, { error: "Please choose a .docx file" });
        }
        const bytes = Buffer.from(body.data, "base64");
        if (!bytes.length) return sendJSON(response, 400, { error: "The selected file is empty" });
        const uploadDir = path.join(ROOT, "uploads");
        await fs.mkdir(uploadDir, { recursive: true });
        temporaryFile = path.join(uploadDir, `${sha256(bytes).slice(0, 12)}-${fileName}`);
        await fs.writeFile(temporaryFile, bytes);
        importedPath = temporaryFile;
      }
      if (!importedPath) return sendJSON(response, 400, { error: "Choose a .docx file" });
      const result = await createProjectFromPath(importedPath, {
        ...body,
        name: body.name || undefined,
      });
      watchProject(result.project);
      return sendJSON(response, result.existing ? 200 : 201, result);
    } finally {
      if (temporaryFile) await fs.rm(temporaryFile, { force: true });
    }
  }
  if (method === "GET" && url.pathname === "/api/projects/resolve") {
    const project = await findProjectByPath(url.searchParams.get("cwd") || process.cwd());
    if (!project) {
      return sendJSON(response, 404, {
        error: "No PaperDiff project matches the current workspace",
      });
    }
    return sendJSON(response, 200, {
      project: {
        ...project,
        workingFile: path.join(project.dir, "work", "current.html"),
      },
      templates: listTemplates(project, await listCustomTemplates()),
    });
  }

  let match = url.pathname.match(/^\/api\/projects\/([^/]+)$/);
  if (method === "GET" && match) {
    const project = await getProject(decodeURIComponent(match[1]));
    if (!project) return sendJSON(response, 404, { error: "Project not found" });
    return sendJSON(response, 200, {
      ...project,
      templates: listTemplates(project, await listCustomTemplates()),
      workingFile: path.join(project.dir, "work", "current.html"),
    });
  }

  match = url.pathname.match(/^\/api\/projects\/([^/]+)\/versions$/);
  if (match && method === "GET") {
    return sendJSON(response, 200, { versions: await listVersions(decodeURIComponent(match[1])) });
  }
  if (match && method === "DELETE") {
    const projectId = decodeURIComponent(match[1]);
    const body = await readJSONBody(request);
    const result = await deleteVersions(projectId, body.versionIds);
    broadcast({ type: "versions.deleted", projectId, versionIds: result.deletedVersionIds });
    return sendJSON(response, 200, result);
  }

  match = url.pathname.match(/^\/api\/projects\/([^/]+)\/html$/);
  if (method === "GET" && match) {
    const projectId = decodeURIComponent(match[1]);
    const version = url.searchParams.get("version");
    const html = await readVersionHtml(projectId, version === "current" ? null : version);
    response.writeHead(200, {
      "content-type": "text/html; charset=utf-8",
      "cache-control": "no-store",
    });
    response.end(html);
    return;
  }

  match = url.pathname.match(/^\/api\/projects\/([^/]+)\/diff$/);
  if (method === "GET" && match) {
    const projectId = decodeURIComponent(match[1]);
    const diff = await diffVersions(
      projectId,
      url.searchParams.get("version"),
      url.searchParams.get("parent"),
    );
    const marked = markDiff(diff.old, diff.new);
    return sendJSON(response, 200, {
      ...diff,
      old: marked.old,
      new: marked.new,
      summary: marked.summary,
    });
  }

  match = url.pathname.match(/^\/api\/projects\/([^/]+)\/checkpoint$/);
  if (method === "POST" && match) {
    const projectId = decodeURIComponent(match[1]);
    const body = await readJSONBody(request);
    const version = await createCheckpoint(projectId, body);
    broadcast({ type: "version.created", projectId, version });
    return sendJSON(response, 201, { version });
  }

  match = url.pathname.match(/^\/api\/projects\/([^/]+)\/work$/);
  if (method === "PUT" && match) {
    const projectId = decodeURIComponent(match[1]);
    const body = await readJSONBody(request);
    const project = await updateWork(projectId, body.html);
    broadcast({ type: "work.updated", projectId });
    let version = null;
    if (body.checkpoint) {
      version = await createCheckpoint(projectId, {
        title: body.title || "Manual edit",
        actor: "user",
        kind: "manual",
      });
      broadcast({ type: "version.created", projectId, version });
    }
    return sendJSON(response, 200, { project, version });
  }

  match = url.pathname.match(/^\/api\/projects\/([^/]+)\/template$/);
  if (method === "POST" && match) {
    const projectId = decodeURIComponent(match[1]);
    const body = await readJSONBody(request);
    const project = await updateProjectTemplate(projectId, body.templateId);
    broadcast({ type: "template.updated", projectId, templateId: project.template.id });
    return sendJSON(response, 200, { template: project.template, project });
  }

  match = url.pathname.match(/^\/api\/projects\/([^/]+)\/assets$/);
  if (method === "POST" && match) {
    const projectId = decodeURIComponent(match[1]);
    const body = await readJSONBody(request);
    const bytes = Buffer.from(body.data || "", "base64");
    const asset = await replaceAsset(projectId, body.name, bytes, path.extname(body.name || ".png"));
    return sendJSON(response, 201, { asset });
  }

  match = url.pathname.match(/^\/api\/projects\/([^/]+)\/assets\/(.+)$/);
  if (method === "GET" && match) {
    const projectId = decodeURIComponent(match[1]);
    const rel = decodeURIComponent(match[2]);
    const file = await projectPageFile(projectId, path.join("assets", rel));
    return sendFile(response, file);
  }

  match = url.pathname.match(/^\/api\/projects\/([^/]+)\/preview-final$/);
  if (method === "POST" && match) {
    const body = await readJSONBody(request);
    const preview = await previewFinal(decodeURIComponent(match[1]), body);
    return sendJSON(response, 200, preview);
  }

  match = url.pathname.match(/^\/api\/projects\/([^/]+)\/export$/);
  if (method === "POST" && match) {
    const projectId = decodeURIComponent(match[1]);
    const body = await readJSONBody(request);
    const result = await exportFinal(projectId, body);
    broadcast({ type: "export.created", projectId, result });
    return sendJSON(response, 201, result);
  }

  match = url.pathname.match(/^\/api\/projects\/([^/]+)\/exports\/(.+)$/);
  if (method === "GET" && match) {
    const projectId = decodeURIComponent(match[1]);
    const rel = decodeURIComponent(match[2]);
    const file = await projectPageFile(projectId, path.join("exports", rel));
    return sendFile(response, file);
  }

  match = url.pathname.match(/^\/api\/versions\/([^/]+)\/([^/]+)\/pin$/);
  if (method === "POST" && match) {
    const projectId = decodeURIComponent(match[1]);
    const versionId = decodeURIComponent(match[2]);
    const body = await readJSONBody(request);
    const version = await setPinned(projectId, versionId, body.pinned);
    return sendJSON(response, 200, { version });
  }

  if (method === "POST" && url.pathname === "/api/events/guard") {
    const body = await readJSONBody(request);
    const project = await findProjectByPath(body.cwd || process.cwd());
    const decision = guardSourceWrite(project, body);
    return sendJSON(response, 200, decision);
  }

  if (method === "POST" && url.pathname === "/api/events/stop") {
    const body = await readJSONBody(request);
    const project = await findProjectByPath(body.cwd || process.cwd());
    if (!project) return sendJSON(response, 200, { ok: true, skipped: "project-not-found" });
    const current = await readVersionHtml(project.id, null);
    const versions = await listVersions(project.id);
    const latest = versions[0];
    const markers = current.match(/<!--PD_BLOCK_START:/g)?.length ?? 0;
    if (!markers) return sendJSON(response, 200, { ok: true, skipped: "invalid-working-html" });
    const version = await createCheckpoint(project.id, {
      title: cleanTitle(body.last_message || "Agent revision"),
      actor: body.agent || "codex",
      kind: "agent",
    });
    const created = version.id !== latest?.id;
    if (created) broadcast({ type: "version.created", projectId: project.id, version });
    return sendJSON(response, 200, {
      ok: true,
      projectId: project.id,
      version,
      url: `/p/${project.id}/v/${version.id}`,
      created,
    });
  }

  if (method === "GET" && url.pathname === "/api/events") {
    response.writeHead(200, {
      "content-type": "text/event-stream",
      "cache-control": "no-cache",
      connection: "keep-alive",
    });
    response.write(`event: ready\ndata: {}\n\n`);
    clients.add(response);
    request.on("close", () => clients.delete(response));
    return;
  }

  if (url.pathname.startsWith("/vendor/")) {
    const vendor = resolveVendor(url.pathname);
    if (vendor) return sendFile(response, vendor);
  }
  sendJSON(response, 404, { error: "Not found" });
}

function cleanTitle(value) {
  return String(value || "Agent revision").replace(/\s+/g, " ").trim().slice(0, 120);
}

async function serveStatic(response, pathname) {
  if (pathname.startsWith("/vendor/")) {
    const vendor = resolveVendor(pathname);
    if (!vendor) throw Object.assign(new Error("Vendor file not found"), { status: 404 });
    return sendFile(response, vendor);
  }
  let relative = pathname === "/" ? "index.html" : pathname.replace(/^\/+/, "");
  if (/^p\/[^/]+\/v\/[^/]+$/.test(relative)) relative = "index.html";
  const file = safeJoin(WEB_ROOT, relative);
  await sendFile(response, file);
}

async function sendFile(response, file) {
  const data = await fs.readFile(file).catch((error) => {
    if (error.code === "ENOENT") throw Object.assign(new Error("File not found"), { status: 404 });
    throw error;
  });
  response.writeHead(200, {
    "content-type": mimeFor(file),
    "content-length": data.length,
    "cache-control": /\.woff2$/i.test(file) ? "public, max-age=3600" : "no-store",
  });
  response.end(data);
}

function resolveVendor(pathname) {
  if (pathname === "/vendor/temml.js") {
    return path.join(TOWORD_ROOT, "node_modules/temml/dist/temml.min.js");
  }
  if (pathname === "/vendor/mathlive/mathlive.min.mjs") {
    return path.join(TOWORD_ROOT, "node_modules/mathlive/mathlive.min.mjs");
  }
  if (pathname === "/vendor/mathlive/mathlive-static.css") {
    return path.join(TOWORD_ROOT, "node_modules/mathlive/mathlive-static.css");
  }
  const font = pathname.match(/^\/vendor\/mathlive\/fonts\/([^/]+)$/);
  if (font) return path.join(TOWORD_ROOT, "node_modules/mathlive/fonts", font[1]);
  return null;
}

async function readJSONBody(request) {
  const chunks = [];
  let size = 0;
  for await (const chunk of request) {
    size += chunk.length;
    if (size > MAX_BODY) throw Object.assign(new Error("Request body too large"), { status: 413 });
    chunks.push(chunk);
  }
  if (!chunks.length) return {};
  return JSON.parse(Buffer.concat(chunks).toString("utf8"));
}

function sendJSON(response, status, value) {
  const body = Buffer.from(JSON.stringify(value));
  response.writeHead(status, {
    "content-type": "application/json; charset=utf-8",
    "content-length": body.length,
    "cache-control": "no-store",
  });
  response.end(body);
}

function broadcast(value) {
  const data = `event: message\ndata: ${JSON.stringify(value)}\n\n`;
  for (const client of clients) client.write(data);
}

function watchProject(project) {
  if (!project || knownProjects.has(project.id)) return;
  const file = path.join(ROOT, "projects", project.id, "work", "current.html");
  let timer = null;
  import("node:fs").then(({ watch }) => {
    try {
      const watcher = watch(file, () => {
        clearTimeout(timer);
        timer = setTimeout(() => broadcast({ type: "work.changed-on-disk", projectId: project.id }), 350);
      });
      knownProjects.set(project.id, { watcher, project });
    } catch {
      // The browser still offers a manual refresh if the platform watcher is unavailable.
    }
  });
}

await ensureStore();
const projects = await listProjects();
for (const project of projects) watchProject(project);
server.listen(DEFAULT_PORT, HOST, () => {
  console.log(`PaperDiff listening at http://${HOST}:${DEFAULT_PORT}`);
  console.log(`Data directory: ${ROOT}`);
});

process.on("SIGINT", () => {
  for (const { watcher } of knownProjects.values()) watcher.close();
  server.close(() => process.exit(0));
});
